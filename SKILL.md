---
name: factset-monitor
description: Weekly tracker for FactSet's Earnings Insight - reads the PDF (its charts are pictures) into numbers, keeps a Google Sheet and a Google Doc up to date, and shows which S&P 500 sectors have earnings growth above the index, how quarterly and full-year growth estimates change, how analysts revise next year's earnings, and forward P/E against its own 5- and 10-year averages. Use it to set up such a tracker, to add a new weekly issue, to replace an issue by a corrected version, to check the tracker, or to write the weekly summary e-mail, including Chinese requests such as FactSet周报, Earnings Insight, 盈利增速, 板块跑赢标普500, 板块盈利, 盈利预测修正, 上调下调, 远期市盈率, 财报季, 追踪表, 每周更新 - even if they do not mention FactSet by name but ask to track S&P 500 sector earnings week by week.
---

# FactSet monitor

FactSet publishes *Earnings Insight* most Fridays. This skill turns each issue into about 400 rows of numbers, adds
them to a Google Sheet whose tabs are all formulas, checks every formula independently, and updates a Google Doc
report in place. Scripts do all the arithmetic; you read the issue, write the few sentences that need a reader, and
look at everything that a script marks `STOP`, `CHECK` or `NOTE`.

**The repository holds no FactSet data.** No PDFs, numbers, digests or glyph pictures. The user builds those from
issues they download themselves, and they live in a private *data folder* outside any git repository.

## Rules

- FactSet's data and text are for the user's own analysis. Never put them in a repository, publish them, forward them,
  or change the sharing of the Drive files.
- Facts only. No advice to buy or sell, no target prices, no ratings, and no guessed causes: give a reason only where
  FactSet gives it.
- Never state a number that is not in the Sheet or in the text of an issue. If FactSet left something out, say so; do
  not fill the gap with an old number.
- "Beats the index" means: the sector's year-over-year earnings growth is above that of the S&P 500 for the same
  period. Share prices are a separate column.
- Edit the Sheet and the Doc in place, so that their links stay the same. What the user changed by hand stays; ask when
  you cannot tell.
- Do not work around a `STOP`, and do not type a number over a formula to make a check pass.
- Write to the user in their language. The Sheet, the report and the e-mail are in Chinese.

## What you need

- Python 3 with `python-docx openpyxl numpy pillow`, poppler (`pdftotext`, `pdfimages`, `pdftoppm`) and `curl`.
- Tools that can read and write Google Drive, Sheets and Docs (for the e-mail also Gmail). Tool names in the
  references are those of Claude's Google connectors; others with the same functions work too.
- Closing prices of the S&P 500 and the 11 sector ETFs, and the 10-year Treasury yield, from any source (for example
  the FMP connector).
- Network access to `advantage.factset.com`.

## Where things are

| | |
|---|---|
| data folder | private, permanent, yours to choose: `config.json`, `raw_rows.json`, `files.json`, `typed.json`, `known_eps.json`, `topics.json`, `report.json`, `report.txt`, `glyphs.pkl`, `clean/`, `reports/` |
| work folder | temporary, a new one for every update: `<work>/code` (the scripts) with a copy of the private files next to it |

```
bash scripts/start.sh <data folder> <new work folder>      # makes the work folder
cd <new work folder>/code                                  # run everything from here
bash save.sh <work folder> <data folder>                   # at the end: writes the private files back
```

## Which reference to read

| The user wants | Read |
|---|---|
| a tracker, and the data folder is empty | `references/setup.md`, then `references/reader.md` |
| this week's update, a corrected issue, an update that stopped halfway, a new quarter or year | `references/weekly.md` |
| to know how a number is worked out, or why one looks odd | `references/method.md` |
| the reader does not know a picture | `references/reader.md` |

Read `references/method.md` before you write a sentence about revisions, sector prices or the three screens.

## The weekly update in short

1. `start.sh`, then `fetch.py` from the last stored issue. No new issue: stop there.
2. Export the Sheet, read the Doc, run `selftest.py --sheet … --doc …`. Anything but `ALL OK` comes first.
3. `issue.py` reads the PDF; teach it unknown pictures; store the text in `clean/`; read the text yourself.
4. `to_sheet.py` compares with the last issue and prints the requests for the Sheet; send them once.
5. Update the cells that are written by hand; `to_sheet.py --append`; export; `check_sheet.py` must end with
   `all assertions passed`.
6. `report.json` and `topics.json`, `check_quotes.py`, `build_report.py`, `doc_diff.py`; send the difference to the Doc.
7. `typed.py --store`, `selftest.py` again, `save.sh`.
8. Tell the user which sectors beat the index and what changed; send the e-mail if they asked for one.

Each step is explained in `references/weekly.md`. Every script describes its use at the top of the file.
