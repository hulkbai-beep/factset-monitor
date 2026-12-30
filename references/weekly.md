# The weekly update

All commands run in `<work>/code`. `<data>` is the data folder. Large tool results are stored as files; copy them to the
place named here. Follow every `STOP` and look into every `CHECK`; do not work around them.

## 0. Work folder

```
bash <skill>/scripts/start.sh <data> <work> && cd <work>/code && python3 selftest.py
```

Use a new, local work folder each time. It prints the last stored issue. 参数和说明 B15 in the Sheet must show the same day. A later day in the Sheet: see
"An update that stopped halfway". An earlier day: write nothing, find out why.

## 1. Is there a new issue?

`python3 fetch.py .. <date of the last stored issue>`. Several issues: do steps 2 to 5 for each, oldest first, and steps 6 to 9 once at the
end. No issue: stop. If the Author's Note on page 1 of the last issue did not announce a pause, tell the user in one
line. If the last stored issue has no A in its file name, also give
the day before it as the start: a corrected version may have come out.

**Before the first change** export the Sheet as xlsx, `read_doc` the report, and run
`python3 selftest.py --sheet <xlsx> --doc <read_doc result>`. Continue at `ALL OK`. Otherwise:

- `raw rows` fails and the last issues differ: "An update that stopped halfway".
- `raw rows` fails within the same issue: compare the row it names with the PDF. Never overwrite the Sheet unasked.
- something else fails: somebody edited the Sheet or the Doc, most likely the user. `TYPED` lists cells, `DIFFERENT` formulas that
  were overwritten, `-`/`+` sentences. Keep the user's changes: put a changed sentence into `report.json` or `topics.json`, accept changed cells
  with `typed.py <xlsx> --store`, add a tab of the user's to `KNOWN` in `check_sheet.py`. Ask before you restore an overwritten formula.

Keep this export: the e-mail compares with it (`--before`).

## 2. Store the PDF

Upload it to the PDF folder of its year (`pdf_folders` in `config.json`; make a new one for the first issue of a year) with `disableConversionToGoogleType: true`, add the id to `../files.json`.

## 3. Read the numbers

Get the closing prices of the trading day before the issue for the S&P 500 and the 11 ETFs, and the 10-year yield of that day. FactSet
sometimes uses the close of one day earlier: use the day whose index close is printed in the text, for all of them.

```
python3 issue.py ../<PDF> 2031-01-10 ../iss --px 2031-01-09 --y10 4.00
```

Add `--mag` when the article of the week gives the growth of the seven large companies and the other 493.

The growth of the S&P 500 without NVIDIA and Micron is read from the text when an issue gives it for a full year. Many issues do not: leave it out then, and do not
use a number that leaves out only one of the two. When `problems.txt` says `… in other words`, read the sentence and adapt `TWO` in `issue.py`.

- Rows: about 430, about 480 from January to March (one more full year), fewer when a chart is missing.
- Unknown pictures must be 0: `reader.md`.
- A few problems are normal. `printed …, bar says …` off by 0.1 to 0.3 is rounding. `two values for …`: text and chart disagree, the
  chart is kept; look at the PDF. `expected … chart(s)`: is the chart really missing? `text pattern not found`: look for the sentence in
  `clean.txt`; if FactSet changed the wording, change the pattern in `issue.py`. Ten or more problems: something was misread, stop.

`cp ../iss/clean.txt ../clean/2031-01-10.txt` and read all of it. Everything you write later comes from here. `issue.py` empties `../iss` at every
start: finish step 5 before you read the next PDF.

## 4. Add it to the Sheet

1. Write `../prices.json`; `python3 to_sheet.py ../iss ../prices.json`. In the first issue after a quarter ends add `季末`. Check every
   `CHECK` against the PDF: later checks start from these rows and cannot see a misread number.
2. Upload `../iss/rows.xlsx` as a temporary Google Sheet, copy its tab into the tracker (`copy_sheet_to_another_spreadsheet`), note the new
   sheetId.
3. Ask `get_spreadsheet` for the rowCount of 原始数据. It must be the number of local rows plus 1.
4. Write `../week.json`; `python3 to_sheet.py --requests ../iss <rowCount> <new sheetId> ../week.json`; send the printed requests in one
   `update_spreadsheet` call, once.
5. Trash the temporary Sheet, which you made yourself. No temporary tab may remain in the tracker.

`quarter` in `week.json` is the quarter whose results the issue is about. It moves on with the first issue of March, June, September and December.

## 5. Cells written by hand, then the check

Go through the table below and change what this issue changed. Then export to `../gx/sheet.xlsx`:

```
python3 to_sheet.py --append ../iss ../raw_rows.json
python3 check_sheet.py ../gx/sheet.xlsx ../raw_rows.json
```

It works out every formula again from the raw rows. It must end with `all assertions passed`. `DIFFERENT 页!格子: shows …, should be …`: find
the cause (overwritten formula, parameter not moved on, wrong row count), do not type the number. Read each `NOTE`. Export a PDF and look at the
first 14 pages: `bash look.sh <pdf> ../see 80 14`.

### Cells written by hand

| Tab | Cells |
|---|---|
| 总览 | L9 and L11:L22 (what to know about each sector, with the issue); G10 and H10 (预期, until the year is reported); L44, L45:N45, O46, O54 (headings and rules: only when a rule changes) |
| 每周要点 | A, B, G, H, I, J: written by `week.json`; G, H and I may not be empty |
| 财报季 | B4 and B20 (quarters shown); A38:A44 (periods); the list of one-off effects from row 49, at most 13 for a sector |
| yearly tab | B7, C7, titles with years, L12:L23, L51:L62, L70:L81, D107:E119 (prices from FactSet's charts), L108:L119, I125:I132, A134:A136, chart titles |
| 单个板块, 板块增速 | B4 / B4, B5: choices, leave them to the user |
| 大盘 | the axis ranges of the charts, when a value leaves them |
| 参数和说明 | B5:B14 parameters; texts that go out of date: B33, B34, B40 and following, B49 |

## 6. The report

1. In `../topics.json` add a digest of the article of the week in your own words; leave out articles about target prices and ratings. In
   `../report.json` rewrite every paragraph that is no longer true, and give it the `issue` it takes its numbers from.
2. `python3 check_quotes.py 2031-01-10`: missing must be 0. Then read the printed sentences: sector, period and direction are yours to check.
3. `python3 build_report.py ../gx/sheet.xlsx ../report.docx`, and read `../report.txt` completely. Words such as 上调 and 下调 beside a changed number are the most
   common mistake.
4. `read_doc` into `../live.json`; `python3 doc_diff.py ../live.json ../report.docx ../diff.json`. A `DROP` or change that is not yours is probably the
   user's: stop and ask.
5. `python3 doc_batch.py ../diff.json list`, then send batch 1, 2, 3 … with `update_doc`, each with
   `writeControl.requiredRevisionId` from a fresh read (`bash rev.sh ../live.json`).
6. Read again: 0 differences. `python3 doc_style.py ../live.json`, and look at an exported PDF.

## 7. Save

Export the Sheet again if you touched it after step 5.

```
python3 typed.py ../gx/sheet.xlsx              # every line must be a change of yours
python3 typed.py ../gx/sheet.xlsx --store
python3 selftest.py --sheet ../gx/sheet.xlsx --doc ../live.json
bash save.sh <work> <data>
```

Save only after `ALL OK`.

## 8. E-mail (only if the user asked for one)

Write `../mail.json`, run `weekly_mail.py` (both described at the top of the script), look up every `CHECK`, read the text. The three screens and the three reference lines come from
the Sheet; do not change them by hand. Search the sent mail
for the subject first, so that nothing goes out twice. Send `mail.html` unchanged, only to the address the user gave for this.
If sending fails, give the user the text and the reason; do not look for another way.

## 9. Tell the user

A few full sentences with both links: which sectors beat the index for the current quarter and whether the list changed; how the
latest quarter and next year moved; whether a screen changed. Say so when little changed. Name the issue when the screens use an older one.
In the week when the current quarter moves on, compare the same quarter with the same quarter.

## Quarter and year changes

`check_sheet.py` reports parameters that were forgotten or moved too early. Texts it does not see.

- **FactSet first gives growth by sector for the new quarter** (usually the second Friday of January, April, July, October): move
  参数和说明 B6:B9 on by one quarter. Sentences that say "first quarter" now need the year.
- **First issue after a quarter end:** `季末` prices in `prices.json`. After December 31 set B14 to `<year>-12-31收盘`.
- **Middle of the second month of a quarter**, when most results are in: 财报季 B4 to the quarter just reported, B20 to the one before.
- **First issue of March, June, September, December:** `quarter` in `week.json` moves on.
- **January to March:** FactSet gives three full years. The Sheet keeps last year and this year; the third one is stored in 原始数据.
- **End of March**, all results of the year in: 总览 G10 becomes 已公布.
- **April**, when FactSet stops giving last year: B10 and B11 move on by a year, 总览 G10 goes back to 预期, and `new_year.py` opens the tab of the new
  year. Not earlier: the revisions need 13 weeks of the new pair of years. Review the texts of 参数和说明 that name years.
- **Last issue of the year:** `new_year.py <year> --end …`, otherwise the yearly tab loses its revisions in January.

## A corrected version of a stored issue

1. Store the new PDF, change its id in `files.json` and the link in 每周要点.
2. Run `issue.py` with the same date, `--px` and `--y10` (they stand in `raw_rows.json`), and `--mag` for the same periods with the numbers of the
   new PDF. `diff` the old and new text. Write `prices.json` with the stored prices and run `to_sheet.py ../iss ../prices.json`.
3. `python3 to_sheet.py --replace ../iss ../raw_rows.json` lists what changed, changes the local rows and prints the requests. It works once; to
   repeat it, copy `raw_rows.json` from `<data>` again. Look at every row that goes.
4. Send the requests, correct the texts that quote the issue, replace `clean/<date>.txt`, and go on with `check_sheet.py` (no `--append`).

## An update that stopped halfway

The Sheet has the issue, the data folder has not. Do not send the requests of step 4 again.

1. Get the PDF from Drive (its id is in the link in 每周要点 J5). Take prices, yield and the numbers for `--mag` from the rows of that issue in 原始数据.
2. Run step 3 and `to_sheet.py` 1), then `--append`, and the check of step 5. Remove a temporary tab or file that this update left.
3. Compare the cells written by hand and the report with that issue: what fits its date and numbers was written by the last update,
   anything else is probably the user's. Then finish steps 6 and 7.
