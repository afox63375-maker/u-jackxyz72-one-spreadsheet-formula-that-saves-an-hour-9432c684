#!/usr/bin/env python3
"""Write the one-formula guide to entry.txt in the output directory."""

import os
from pathlib import Path

ENTRY = """Category Totals, Sorted, in One Cell (Excel 365)
A=Category, B=Amount, headers row 1. Paste in D2:
=LET(a,A2:A10000,b,B2:B10000,d,UNIQUE(FILTER(a,a<>"")),SORT(HSTACK(d,MAP(d,LAMBDA(x,SUMIF(a,x,b)))),2,-1))
Each category once, summed, spilled biggest-first: a self-rebuilding pivot table - no helper column, no Refresh, no SUMIF dragged down hundreds of rows.

Example A2:B7 -> spills D2:E4
Travel|120   Travel|200
Meals|45     Software|75
Travel|80    Meals|60
Software|75
Meals|15
(blank)|999
When to use: month-end category summaries that stay current as expense rows land.

Error checklist:
- Header as a category: ranges start at row 2 on purpose; keep them there.
- Total too low: SUMIF skips text-stored amounts; retype or convert via VALUE.
- #SPILL!: spill area blocked; clear below/right of D2.
- Blank category: dropped even with an amount (999); blank amount = 0.
- #NAME?: needs Excel 365; older Excel lacks UNIQUE/FILTER/HSTACK/MAP.
"""


def main() -> None:
    out_dir = Path(os.environ.get("MAKEFUN_OUTPUT_DIR", "/output"))
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "entry.txt").write_text(ENTRY, encoding="utf-8")


if __name__ == "__main__":
    main()
