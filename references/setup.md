# First setup

The result is a Sheet, a Doc and a data folder that belong to the user. Plan for a long first session: teaching the
reader takes the first issue, and the Sheet needs enough history.

**How much history.** `new_tracker.py` needs four quarters in a row with growth by sector, and two full years. One issue
gives one or two quarters, so read at least seven or eight months of issues, better twelve: the Sheet shows a window of
12 months, and the 13-week revision needs 13 weeks.

## 1. Data folder

Ask the user where the private files may stay. Not in a git repository: `start.sh` refuses one that does not ignore the
folder. Then:

```
bash scripts/start.sh <data folder> <work folder> && cd <work folder>/code
python3 selftest.py                      # are the tools there?
python3 fetch.py .. <day before the first issue>
```

`fetch.py` tries every Thursday and Friday. A date without a file is normal. Old issues may have been taken off the site;
then ask the user for the PDFs they have.

In Drive make a folder for the tracker and a subfolder for the PDFs of each year, all private. Upload each PDF as it is
(`disableConversionToGoogleType: true`) and write its id into `../files.json`: `{"2031-01-10":"<Drive id>"}`.

## 2. Read the issues, oldest first

For the first issue read `reader.md`: the glyph dictionary starts empty. Then, for each issue:

```
python3 issue.py ../<PDF> 2031-01-10 ../iss --px 2031-01-09 --y10 4.00
cp ../iss/clean.txt ../clean/2031-01-10.txt
python3 to_sheet.py ../iss ../prices.json
python3 to_sheet.py --append ../iss ../raw_rows.json
```

`prices.json` is described in `to_sheet.py`. In the first issue after a quarter ends add the closing prices of the
quarter end (`季末`); the oldest issue should have those of the last December 31. What `CHECK` lines and problems mean
is in `weekly.md`, steps 3 and 4. Run `save.sh` now and then: it is safe to repeat, and a lost work folder then costs little.

Look at a sample against the PDF, at least one whole issue and a few charts of every type, before you trust the reader.

## 3. The Sheet

Write `../weeks.json`, one entry for each issue: `{"2031-01-10":{"change":"…","topic":"…","caution":"…"}}` (the most
important change, numbers worth keeping from the article of the week, what to watch when reading). Then:

```
python3 new_tracker.py ../raw_rows.json ../tracker.xlsx ../weeks.json
```

1. Upload `tracker.xlsx` to the Drive folder as a Google Sheet (content type
   `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`, with conversion).
2. `get_spreadsheet` with `sheets.properties`: write the Sheet's id and all tab names with their sheetId into
   `../config.json` (`"tabs":{"总览":123,…}`), with `folder_id`, `pdf_folders` (`{"2031":"<Drive id>"}`) and, for the e-mail, the address the user
   gives you.
3. Google adds empty rows below 原始数据. Send the `deleteDimension` request that `new_tracker.py` printed, with the
   sheetId and rowCount from step 2. Without this the row count check of the weekly update stops.
4. Write the texts that only a reader can write; the list is in `weekly.md`, "Cells written by hand".
5. Export as xlsx to `../gx/sheet.xlsx`; `python3 check_sheet.py ../gx/sheet.xlsx ../raw_rows.json` must end with
   `all assertions passed`. Export as PDF too and look at the first 14 pages with `look.sh`: the check sees no colours and no charts.
6. `python3 typed.py ../gx/sheet.xlsx --store`.

LibreOffice cannot calculate some functions of the template (`FILTER`, `SORT`, `UNIQUE`, `SPARKLINE` in Google's form). Judge the Sheet only in Google Sheets.

## 4. The report

Write `../report.json` and `../topics.json` (formats in `build_report.py`), then:

```
python3 check_quotes.py
python3 build_report.py ../gx/sheet.xlsx ../report.docx
```

Read `../report.txt` from top to bottom. Upload `report.docx` once, as a Google Doc, and write its id into `config.json` as
`doc_id`. `read_doc` it, store the result as `../live.json`; `doc_diff.py ../live.json ../report.docx ../diff.json` should give 0
differences.

## 5. Finish

`python3 selftest.py --sheet ../gx/sheet.xlsx --doc ../live.json`, then `bash save.sh <work> <data folder>`.

Offer the user a weekly job, if their Claude can schedule one: Saturday, in a new session, with a prompt that names this skill, the data
folder, and what may be done without asking. Send e-mail only to an address the user gave, and only if they asked for it.

## Trying it without FactSet's data

`python3 -m unittest discover tests` runs offline with invented numbers. `tests/fake_rows.py` can also fill a whole
Sheet: write `rows()` to a `raw_rows.json`, run `new_tracker.py` on it and upload the result as a test file.
