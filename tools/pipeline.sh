#!/usr/bin/env bash
# pipeline.sh TASK EDITS.json -> XML edits -> data-table anchors -> official judge (grade_smoke.sh). Needs data/ssb2-09-10.zip.
set -euo pipefail
cd "$(dirname "$0")/.."; T=$1; ED=$(realpath "$2"); ROOT=$PWD
if [ -d data/office-root ]; then R=$PWD/data/office-root
  export SOFFICE=$R/usr/bin/soffice SOFFICE_LIBRARY_PATH=$R/usr/lib/libreoffice/program:$R/usr/lib/x86_64-linux-gnu; fi
O=${OUTROOT:-/tmp/w4x/out}/$T; mkdir -p $O
python3 - "$T" "$O/in.xlsx" <<'P'
import json,sys,zipfile
t,o=sys.argv[1:3]; z=zipfile.ZipFile('data/ssb2-09-10.zip'); pre='spreadsheetbench-v2/Debugging/'
d=json.loads(z.read(pre+'dataset.json')); e=[x for x in d if x['id']==t][0]
open(o,'wb').write(z.read(pre+e['spreadsheet_path']))
P
python3 tools/apply_edits.py $O/in.xlsx "$ED" $O/e.xlsx
uv run --no-project -q --with openpyxl==3.1.5 python -I tools/fill_datatable_anchors.py $O/e.xlsx $O/final.xlsx 2>&1 | grep -v -i warn
TASK_ID=$T GRADE_DIR=$ROOT/data/grade-$T REPAIR_FILE=$O/final.xlsx bash grade_smoke.sh 2>&1 | tail -8
