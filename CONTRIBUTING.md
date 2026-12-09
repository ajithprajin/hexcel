# Contributing

Ideas and PRs are welcome. The workbook is generated, so please change the generator, not the .xlsx by hand.

## Workflow

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install openpyxl
python build_workbook.py          # rewrites Catan-Map-Generator.xlsx
```

Open the file, press F9 a lot, and check that the **Board audit** panel stays all green.

## Ground rules

- Plain formulas only. No macros, no VBA, no dynamic-array-only functions, so it keeps working in Excel, LibreOffice and Google Sheets.
- Keep the Engine tab understandable. Comment anything clever in the builder script.
- Do not add personal data (names, emails) to the dice log or anywhere else.

## Good first ideas

- 5-6 player board (30 hexes, extension tokens and harbours)
- Seafarers / Cities & Knights variants
- Port placement that respects "no two harbours on the same coast stretch"
- A fairness score per board (pips per resource per spot)
- Dice-roll log with a running histogram
