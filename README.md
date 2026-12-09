# Hexcel: a Catan map generator that lives in a spreadsheet

Press **F9**, get a fresh Catan board. That's the whole product.

No macros, no add-ins, no scripts to run. One `.xlsx` file made entirely of plain formulas: it shuffles the tiles, deals the number tokens, drops in the harbours, and refuses to hand you a board where a 6 sits next to an 8.

> **Origin story.** Back in 2021 we went full Catan nerd and built an Excel map creator by hand, plus a spreadsheet of our own dice rolls. This repo is the 2026 upgrade: rebuilt from scratch with Claude, with real shuffling rules, a board audit, shareable board codes and a proper statistical look at those old dice rolls.

![The generator sheet showing a shuffled board, controls, dice roller and audit](docs/map-generator.png)

## Quick start

1. Download [`Catan-Map-Generator.xlsx`](Catan-Map-Generator.xlsx).
2. Open it in Excel (or LibreOffice, or upload it to Google Sheets).
3. Press **F9** (Mac: `Fn+F9` or `Cmd+=`), or pick another option in the green **ROLL** cell, for a new board.

That's it. Set up the board on the table, tick the audit panel green, play.

## What's on the sheet

| Area | What it does |
|---|---|
| **Board** | 19 land hexes, 18 number tokens (pip dots, 6 and 8 in red) and 9 harbours. Standard base-game contents. A harbour serves the two corners at the ends of the coast edge it touches |
| **Roll cell** | The green button-style cell: pick a different option from its dropdown to reshuffle (same as F9, works everywhere) |
| **Controls** | *Board code* to freeze and share a board, *No touching 6 & 8* (official rule), *No touching equal numbers* (stricter, optional) |
| **Dice roller** | Two real dice, rerolled on every F9. A 7 lights up red |
| **Board audit** | Counts every resource and token and checks the red-neighbour rule. Green ticks mean the board is legal |

Yellow cells are yours to edit. Everything else is a formula.

**How it works.** Excel can't loop until something works, so the **Engine** tab shuffles **300 complete boards at once**, one per row (`RAND()` keys turned into a permutation with `RANK()`), tests each against the rules, and shows the first one that passes. With the official rule about 1 in 7 boards passes; with the stricter rule about 1 in 35, and the status cell says `RE-ROLL` if all 300 fail (rare, press F9 again).

**Board codes.** Leave blank for a new board every F9. Type a number from 1 to 999,999 and the `RAND()` calls are swapped for a deterministic hash, so the same code always gives the same board. Share the number and everyone plays the same map.

## Dice findings

Do the dice we actually play with behave? We rolled two dice **150 times** and ran a chi-square test (the `Dice Analysis` tab does it live, with a chart and Z-scores).

![Observed vs expected counts for 150 rolls](docs/dice-analysis.png)

| Test | χ² | df | p-value | Reading |
|---|---|---|---|---|
| Sums vs fair 2d6 | 8.60 | 10 | **0.57** | Nothing suspicious. Consistent with fair dice |
| Sums vs a flat 2 to 12 spread | 18.96 | 10 | **0.04** | Rejected: two dice do *not* behave like one 11-sided die |

Each die on its own also looks fair (p = 0.46 and 0.48).

- **The 7 showed up 18 times against 25 expected.** The biggest gap in the table, but only 1.6 standard deviations off, well inside normal variation. Streaks without a 7 feel unfair and aren't.
- **`RANDBETWEEN(1,12)` is not two dice.** The spreadsheet this grew from drew a single number from 1 to 12, which makes every value equally likely (including a 1) and a 7 half as common as it should be. The roller here uses `RANDBETWEEN(1,6)+RANDBETWEEN(1,6)`.

150 rolls only catch fairly large bias, so "no evidence of unfairness" is not "proven fair". Add your own rolls at the bottom of the `Dice Rolls` tab (up to row 501) and the analysis updates itself.

## Compatibility

Built for Excel with standard functions only, and confirmed working in Google Sheets (recalculates on edit rather than F9) and LibreOffice.

## Contributing

Tests, rebuild instructions and ideas (5-6 player board, Seafarers, a per-board fairness score) are in [CONTRIBUTING.md](CONTRIBUTING.md).

## License

MIT, see [LICENSE](LICENSE). CATAN is a trademark of CATAN GmbH; this is an unofficial fan project and is not affiliated with or endorsed by them.
