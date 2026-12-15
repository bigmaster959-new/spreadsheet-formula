"""One spreadsheet formula that saves an hour.

Draft 1 considered a plain SUMIFS per category. It is correct
but still makes the reader list every category by hand and
drag the formula down, so it saves minutes, not an hour.

Draft 2 therefore builds the whole summary in one cell:
unique categories, a total for each, sorted high to low,
with new categories appearing on their own. Google Sheets
does this with QUERY; Excel 365 needs LET/UNIQUE/FILTER
plus MAP/SUMIF, then SORT. Both were checked against the
example by recomputing the totals in Python: Books 40+60
=100, Food 30, Games 25, and the blank-category 999 row
must be dropped by both versions.

The 1000-character cap forces terse error fixes. The traps
kept are the ones that silently corrupt totals (text
amounts, a header row counted as a category, ranges that
stop short) plus the loud ones (#SPILL!, #NAME?).
"""

import os

ENTRY = """A sorted totals table from a messy list - no pivot, no dragging SUMIFs.
When: sales/expenses by category; paste once, new categories appear, totals re-sort.
Google Sheets (in D1):
=QUERY(A2:B,"select A,sum(B) where A is not null group by A order by sum(B) desc label A 'Category',sum(B) 'Total'")
Excel 365 (in D1):
=LET(c,UNIQUE(FILTER(A2:A1000,A2:A1000<>"")),VSTACK({"Category","Total"},SORT(HSTACK(c,MAP(c,LAMBDA(x,SUMIF(A2:A1000,x,B2:B1000)))),2,-1)))
Example A:B -> D:E
Category Amount | Category Total
Books 40 | Books 100
Games 25 | Food 30
Books 60 | Games 25
Food 30 |
(blank) 999 | (dropped)
Error checklist:
- #SPILL!: clear cells below/right of D1; result spills there.
- Total too low: text amounts ('40, left-aligned) are ignored; retype as numbers.
- Header in results: start at row 2, not A1.
- New rows missing (Excel): extend both 1000s together; Sheets A2:B is open-ended.
- #NAME?: old Excel lacks UNIQUE/HSTACK - update or use Sheets. 'Books ' vs 'Books' split; trim names.
"""

LIMIT = 1000
TARGET = "/output/entry.txt"


def validate(text):
    if not text.strip():
        raise ValueError("entry is blank")
    if len(text) > LIMIT:
        raise ValueError(f"{len(text)} characters; cap is {LIMIT}")
    for needle in ("=QUERY(", "=LET(", "Books 100", "Error checklist:"):
        if needle not in text:
            raise ValueError(f"missing {needle!r}")
    text.encode("utf-8")


def main():
    validate(ENTRY)
    folder = os.path.dirname(TARGET)
    if folder:
        os.makedirs(folder, exist_ok=True)
    with open(TARGET, "w", encoding="utf-8") as handle:
        handle.write(ENTRY)
    with open(TARGET, encoding="utf-8") as handle:
        landed = handle.read()
    if landed != ENTRY:
        raise ValueError("disk copy differs from ENTRY")
    validate(landed)
    print(f"{TARGET}: {len(landed)} of {LIMIT} characters")
    print(landed)


if __name__ == "__main__":
    main()
