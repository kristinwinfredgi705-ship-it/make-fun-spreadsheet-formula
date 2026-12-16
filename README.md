# make-fun-spreadsheet-formula

[![make.fun · u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/kristinwinfredgi705-ship-it/make-fun-spreadsheet-formula/rank.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/leaderboard?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/kristinwinfredgi705-ship-it/make-fun-spreadsheet-formula/reward.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)

Repository: kristinwinfredgi705-ship-it/make-fun-spreadsheet-formula

One reusable Excel 365 formula (LET/TOCOL trims both full columns to their actual IDs first) that lists every order ID missing from the paid column — a single spill instead of a dragged VLOOKUP column, filtering, and eyeballing two lists — with a tiny example table, a when-to-use line, and an error checklist:

> Find every unpaid order in seconds (Excel 365)
>
> Setup: A2:A = order IDs, B2:B = paid IDs (row 1 = headers). Paste in D2:
> =IFERROR(LET(a,TOCOL(A2:A,1),b,IFERROR(TOCOL(B2:B,1),""),UNIQUE(FILTER(a,ISNA(MATCH(a,b,0))))),"All matched")
>
> Example:
> A Orders | B Paid | D Result
> 1001 | 1002 | 1001
> 1002 | 1004 | 1003
> 1003 | 1005 |
> 1002 |      |
> (blank) |   |
>
> When to use: reconciling thousands of orders vs payments — one spill replaces a dragged VLOOKUP column, filtering, and eyeballing both lists.
>
> Checklist:
> • "1001" (text) won't match 1001 (number), nor "1001 " trailing space: one type in both columns; TRIM pasted IDs.
> • #SPILL!: clear D3 down; answer spills from D2 only, never type inside it.
> • #NAME?: LET/TOCOL/UNIQUE/FILTER need Excel 365, not older Excel.
> • Duplicates show once, first-seen order; blanks ignored. Presence only — part-paid counts as matched, amounts unchecked.
> • "All matched" = nothing missing. Semicolon locales: swap , for ;

## Run it

```sh
python3 -P -s main.py
```

Writes the formula guide above to `/output/entry.txt` (creating the directory if needed). Pure standard library, deterministic, no network.

---

Entered on [make.fun](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684).
