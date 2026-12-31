# FactSet monitor

[中文](README.md) | **English**

A Claude skill that turns FactSet's weekly *Earnings Insight* into a Google Sheet and a Google Doc report you can follow over time:

- which S&P 500 sectors have earnings growth above the index
- how quarterly earnings growth develops by sector
- whether analysts are raising or cutting their estimates for the coming quarters and next year

> **This repository contains no FactSet data**: no PDFs, no numbers, no digests, and no glyph pictures taken from the reports. You build
> your own from issues you download, for your own analysis. Do not pass them on or publish them. This project is not affiliated with FactSet.

## What it does

- **Reads the report.** The charts are pictures; the reader recognises each digit and checks it against bar heights and the text. About 400 numbers per issue.
- **Updates the Sheet.** 12 tabs, all formulas (the Sheet, the report and the e-mail are in Chinese).
- **Checks independently.** A second program works out 8,000+ formula cells again from the raw rows, without using the Sheet's formulas.
- **Updates the report in place.** Only what changed is sent, the link stays the same, and your own edits are noticed first.
- **Writes a weekly e-mail** (optional).

Facts only: no advice, no target prices, no ratings.

## Requirements

- Claude with skills, connected to Google Drive, Sheets and Docs (Gmail for the e-mail)
- Python 3 with `python-docx openpyxl numpy pillow`; poppler and curl
- closing prices of the S&P 500 and the 11 sector ETFs, and the 10-year Treasury yield, from any source

## Install

```
git clone https://github.com/hulkbai-beep/factset-monitor ~/.claude/skills/factset-monitor
```

Then ask Claude: "Set up a FactSet tracker with factset-monitor", and later: "Update the FactSet tracker for this week".

The first setup takes much longer than a weekly update. The glyph dictionary comes from FactSet's PDFs and is therefore not included: Claude
teaches the reader about 200 small pictures from your first issue. The Sheet also needs four quarters in a row by sector, so at least
seven or eight months of issues. See [references/setup.md](references/setup.md).

Your data, file IDs and e-mail address live in a private folder of your choice. The scripts refuse a folder inside a git repository that does not ignore it.

## Tests

`python3 -m unittest discover tests` runs offline with invented numbers.

> This tool organises data. It is not investment advice. Check important numbers against the original report.

## License

The scripts, the template and the documentation are under the [MIT License](LICENSE). It does not cover FactSet's reports and data, which remain FactSet's.
