# How the numbers are worked out, and what is easy to get wrong

## 1. Do not subtract two issues to see a revision

FactSet restates earlier estimates. The estimate for the last quarter end, printed in two issues in a row, can differ by a point or more
although no analyst changed anything.

- Each issue sets its numbers against a *comparison day*, the last day of the latest quarter.
- Next year's earnings relative to a fixed base = (1 + last year's growth) × (1 + this year's growth) × (1 + next year's
  growth). This year's upgrades lower next year's growth rate, so the growth rate alone misleads.
- Neighbouring issues are divided by each other. When both have the same comparison day, the change of the
  comparison-day estimate is divided out as well: that part is restatement. The steps are then multiplied together.
- At a change of the comparison day no restatement can be measured; that step keeps a small error.
- Last year's growth is taken from the same issue or the nearest one before it. Leaving it out loses the changes while the
  last results of that year come in.

This is the tab 板块修正. The weekly e-mail shows plain differences of printed numbers, and says so.

## 2. The three screens (三关)

A way to sort sectors, not advice. The limits are defaults of this skill and stand in 参数和说明 B12 and B13; the user may
change them.

1. Growth: next year's growth is above the index.
2. Revision: over 13 weeks up by at least 0.2% and over 4 weeks not down by more than 0.2%. Less than 0.1 point from the limit is
   存疑 (doubtful). FactSet prints one decimal, so smaller changes are noise.
3. Valuation: forward P/E at most 10% above its own 5-year and 10-year average. Above only one of them is 存疑, above both 偏贵.

Only clear passes are counted. A P/E is compared with the sector's own past, never with another sector.

Beside the screens stand three reference columns (总览 L to N, also in the report and the e-mail). They are formulas, do not count for the number of passes, and must not be used to
change a result:

- L repeats the first screen against the growth of the S&P 500 without NVIDIA and Micron (L46). FactSet writes this number only in some issues, so the last
  issue that gave it is used, and O56 names it. Never work it out yourself. The growth of the sectors still includes the two companies.
  Without any number for the year the column says 缺数据; that is normal after the years move on in April.
- M is the 13-week revision minus that of the index, in percentage points.
- N is the distance of the forward P/E from its 5-year average minus the same distance of the index, in points. Positive: dearer than the index,
  each measured against its own past.

## 3. A sector ETF is not the sector

ETFs cap the weight of single stocks. Over a year an ETF and FactSet's sector can differ by many points, and even in
sign. Say "ETF" when the number is from an ETF. For FactSet's own number:

- take it from the text of the issue if it is there; otherwise measure the scatter chart with `price_chart.py` (first without `--range`,
  to see the outermost label of the axis). Good to about half a point per quarter. A dot marked `hidden` cannot be used.
- The chart starts at the beginning of the quarter. For the year, `year_price.py` multiplies the quarters. Write whole numbers and "约".
- When both ways differ by more than 3 points, say so where the number is used.

## 4. Sometimes a chart is missing

FactSet leaves out a chart now and then, most often next year's growth by sector or the sector P/E. Empty cells mean that FactSet gave nothing.
The screens then use the last issue that has the charts, and 总览 says which one. Name that issue in every sentence that uses the
number. Do not copy old numbers into 原始数据.

Occasionally a chart does not fit the EPS numbers of the same issue. Then do not use its list of sectors; write it down in 参数和说明 B34.

## 5. Reported and expected

The quarter that is being reported is a mix of results and estimates ("blended"). The Sheet writes 已公布 with the share of companies that
have reported. Do not compare an estimate for a coming quarter with a finished quarter as if both were results: results
usually come in above the last estimate.

When the text and a chart disagree, the number of the chart is kept.

## 6. Limits of Google Docs

- A picture in a Doc can only come from a public address. These charts must not be public, so the report has tables and
  the charts stay in the Sheet.
- `doc_diff.py` handles changed text, new and dropped paragraphs, rows, columns and tables. It stops at a table that is gone
  while its caption is still there. If you are not sure, try the requests on a copy of the Doc first.
- Positions are valid only for one revision: read the Doc again before every batch.
