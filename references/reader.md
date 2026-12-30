# Teaching the reader

FactSet's charts are pictures without text, so `issue.py` cuts out every digit, label and title and looks it up in a
dictionary of exact pictures, `glyphs.pkl`. The dictionary is not in this repository, because it is made from
FactSet's PDFs. You make your own from the first issue, and it grows by a few pictures a quarter.

## Rounds

```
python3 issue.py ../<PDF> 2031-01-10 ../iss --px … --y10 …
```

ends with a number of unknown pictures and writes `../iss/unknown.png`, a sheet with a tag beside each. Look at it, then

```
python3 issue.py --learn ../iss '{"g0":"12.","t1":["eps_growth","Q1 2031"],"r0":"31-Dec","h2":"Energy"}'
```

and run the first command again. From an empty dictionary the first issue takes about four rounds and 200 pictures: first the
chart titles, then what stands inside the charts whose titles are now known. The next issues of the same quarter need only a few. What
each letter means and which types of titles are read stands at the top of `issue.py`.

- Enlarge the picture if you are not sure. Never guess a digit: a wrong one is wrong in every later issue.
- `"12."` when the decimal point sticks to the digits; write exactly what the picture shows.
- Compare every title with the page of the PDF. A wrong period files the whole chart under another quarter, and nothing
  downstream can see it.
- A chart you do not need still gets a name, so that it is no longer unknown.
- To unlearn a mistake, take `glyphs.pkl` from the data folder again (the last saved state) and repeat the round.

## The two bottom-up EPS charts

Their bars carry no readable year. `../known_eps.json` tells the reader which bar is which: `{"2030":<final EPS>,"2030Q4":<final EPS>}`,
read off the charts by you. One year and one quarter are enough at first. The quarterly chart shows 12 quarters and
moves on, so add newer final values before the old ones leave it.

## Is it right?

The reader checks itself: each label must fit the height of its bar, and the numbers must agree with the text. Problems
are listed in `problems.txt`; see `weekly.md`, step 3. When you teach an issue that is stored already,
`selftest.py --pdf <PDF> --date <date>` compares every number with the stored rows.

If FactSet changes the design of its charts, many problems appear at once. Stop, and adjust `issue.py` before you store
anything.
