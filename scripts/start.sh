#!/bin/bash
# start.sh <data folder> <new work folder>
# Makes the working copy for one update: <work>/code (the scripts of this skill) and the private files of the data folder next to it. Work there, never in the data folder itself.
# A data folder that is empty or does not exist yet is set up first.
s=$(dirname "$(readlink -f "$0")"); w=$2; [ -n "$1" ] && [ -n "$w" ] || { echo "usage: start.sh <data folder> <new work folder>"; exit 1; }
[ -e "$w/code" ] && { echo "$w already holds a working copy: use a new folder"; exit 1; }
mkdir -p "$1/clean" "$1/reports" "$w/code" "$w/gx" "$w/iss" "$w/clean" || exit 1; f=$(readlink -f "$1")
if r=$(git -C "$f" rev-parse --show-toplevel 2>/dev/null); then git -C "$f" check-ignore -q "$f/raw_rows.json" || { echo "STOP: $f lies in the git repository $r and is not ignored. FactSet's data must not get into a repository: use a folder outside"; exit 1; }; fi
[ -f "$f/config.json" ] || { cp "$s/../config.example.json" "$f/config.json"; echo "new data folder: fill in $f/config.json once the Sheet exists"; }
[ -f "$f/raw_rows.json" ] || echo '[]' > "$f/raw_rows.json"
cp "$s"/*.py "$s"/*.sh "$w/code/" && cp -r "$s/../assets" "$w/" || exit 1
for x in "$f"/*.json "$f/glyphs.pkl" "$f/report.txt"; do [ -f "$x" ] && cp "$x" "$w/"; done
cp "$f"/clean/*.txt "$w/clean/" 2>/dev/null
python3 - "$w" <<'P'
import sys,json,os
w=sys.argv[1]; R=json.load(open(w+'/raw_rows.json')); T=sorted(x[:-4] for x in os.listdir(w+'/clean') if x.endswith('.txt')); last=R[-1][0] if R else None
print(f'{w}: {len(T)} texts, {len(R)} rows, last issue: {last or "none yet"}',''if (T[-1] if T else None)==last else f'(but the last text is {T[-1] if T else None}: the folder was not saved completely)')
if not os.path.exists(w+'/glyphs.pkl'): print('no glyphs.pkl yet: the reader has to be taught first, see references/reader.md')
P
