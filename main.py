"""Write the Spreadsheet Formula entry text to the output directory.

Deterministic and offline: the formula guide is fixed below and the
only effect is writing entry.txt, creating the output folder if needed.
"""

import os

ENTRY = """Find every unpaid order in seconds (Excel 365)

Setup: A2:A = order IDs, B2:B = paid IDs (row 1 = headers). Paste in D2:
=IFERROR(LET(a,TOCOL(A2:A,1),b,IFERROR(TOCOL(B2:B,1),""),UNIQUE(FILTER(a,ISNA(MATCH(a,b,0))))),"All matched")

Example:
A Orders | B Paid | D Result
1001 | 1002 | 1001
1002 | 1004 | 1003
1003 | 1005 |
1002 |      |
(blank) |   |

When to use: reconciling thousands of orders vs payments — one spill replaces a dragged VLOOKUP column, filtering, and eyeballing both lists.

Checklist:
• "1001" (text) won't match 1001 (number), nor "1001 " trailing space: one type in both columns; TRIM pasted IDs.
• #SPILL!: clear D3 down; answer spills from D2 only, never type inside it.
• #NAME?: LET/TOCOL/UNIQUE/FILTER need Excel 365, not older Excel.
• Duplicates show once, first-seen order; blanks ignored. Presence only — part-paid counts as matched, amounts unchecked.
• "All matched" = nothing missing. Semicolon locales: swap , for ;
"""


def main() -> None:
    output_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    os.makedirs(output_dir, exist_ok=True)
    path = os.path.join(output_dir, "entry.txt")
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(ENTRY)


if __name__ == "__main__":
    main()
