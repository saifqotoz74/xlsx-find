# xlsx-find

Searches every sheet of an `.xlsx` workbook for a value, in any row or column, and prints `Sheet!Cell` for each match. It replaces doing Ctrl+F with "search entire workbook" by hand and works without Excel or any install (Python 3 standard library only). Hidden sheets are searched too.

**Problem (Reddit):** [how to build a formula to find a value across multiple sheets](https://www.reddit.com/r/excel/comments/1y6c6tf/) (r/excel): the value can be anywhere in the other sheets, any column or row.

## Use
```
python3 xlsx_find.py book.xlsx "A-100"            # contains, ignores case
python3 xlsx_find.py book.xlsx 4521 --exact       # whole cell
python3 xlsx_find.py book.xlsx "Widget" --case    # case-sensitive
```
Output is tab-separated (`Orders!A1<TAB>Widget A-100`) so you can pipe it. Exit code 0 if found, 1 if not. It reads stored values: for formula cells that means the last calculated result.

## Test
`python3 -m unittest -v`
