#!/bin/bash
# save.sh <work folder> <data folder>
# After an update: writes the new and changed private files back (rows, texts, notes, dictionary, new PDFs) and compares them after ten seconds. Deletes nothing. The scripts are not saved: they belong to the skill.
w=$(readlink -f "$1" 2>/dev/null); f=$(readlink -f "$2" 2>/dev/null)
[ -d "$w/code" ] && [ -f "$w/raw_rows.json" ] && [ -f "$f/raw_rows.json" ] || { echo "usage: save.sh <work folder> <data folder>   (the work folder made by start.sh comes first). Nothing was written"; exit 1; }
python3 - "$w" "$f" <<'P' || exit 1
import sys,json,glob
w,f=sys.argv[1:]
try: [json.load(open(x,encoding='utf-8')) for x in glob.glob(w+'/*.json')]; a=json.load(open(w+'/raw_rows.json')); assert all(len(r)==8 for r in a)
except Exception as e: sys.exit(f'STOP: a file of the work folder is damaged: {type(e).__name__} {e}. Nothing was written')
b=json.load(open(f+'/raw_rows.json')); n=[len({r[0] for r in x}) for x in(a,b)]; last=lambda x:x[-1][0] if x else ''
if (last(a),n[0])<(last(b),n[1]): sys.exit(f'STOP: the work folder holds {n[0]} issues up to {last(a)}, the data folder already {n[1]} up to {last(b)}. Nothing was written. Make a new work folder with start.sh and bring your changes over')
P
list=(); add(){ [ -f "$1" ] && ! cmp -s "$1" "$2" && list+=("$1|$2"); }
mkdir -p "$f/reports" "$f/clean" || exit 1
for x in config files topics report known_eps typed raw_rows; do add "$w/$x.json" "$f/$x.json"; done
add "$w/glyphs.pkl" "$f/glyphs.pkl"; add "$w/report.txt" "$f/report.txt"
for x in "$w"/clean/*.txt; do add "$x" "$f/clean/$(basename "$x")"; done
for x in "$w"/20??-??-??_EarningsInsight_*.pdf; do add "$x" "$f/reports/$(basename "$x")"; done
[ ${#list[@]} -eq 0 ] && { echo "nothing to save"; exit 0; }
for p in "${list[@]}"; do cp "${p%%|*}" "${p##*|}" && echo "saved ${p##*|}"; done
sleep 10; bad=0; for p in "${list[@]}"; do cmp -s "${p%%|*}" "${p##*|}" || { echo "differs: ${p##*|}"; bad=1; }; done; [ $bad -eq 0 ] && echo "${#list[@]} files read back, all equal" || { echo "NOT EQUAL: run save.sh again"; exit 1; }
