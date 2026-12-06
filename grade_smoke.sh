#!/usr/bin/env bash
# Run the official judge on a published task, optionally with a candidate repair.
set -euo pipefail

lab=$(cd -- "$(dirname -- "$0")" && pwd)
archive="$lab/data/ssb2-09-10.zip"
task="${TASK_ID:-04_01}"
stage="${GRADE_DIR:-$lab/data/grader-smoke}"
repair="${REPAIR_SCRIPT:-}"
repair_file="${REPAIR_FILE:-}"
if [[ -n "$repair" && -n "$repair_file" ]]; then
    echo "Choose REPAIR_SCRIPT or REPAIR_FILE" >&2
    exit 2
fi
if [[ ! "$task" =~ ^[0-9]{2}_[0-9]{2}$ ]]; then
    echo "Expected a published task ID such as 04_01" >&2
    exit 2
fi
stage=$(realpath -m "$stage")
office="${SOFFICE:-soffice}"
judge=https://raw.githubusercontent.com/RUCKBReasoning/SpreadsheetBench-2/a7bdc2d358e052d35a94768e1f487c0d9e9c0011/evaluation/evaluation.py

mkdir -p "$stage/evaluation" "$stage/staged" "$stage/data/Debugging/raw" "$stage/noop" "$stage/positive-control"
if [[ -n ${GRADER_FILE:-} ]]; then
    cp "$GRADER_FILE" "$stage/evaluation/evaluation.py"
else
    curl -fsSL "$judge" -o "$stage/evaluation/evaluation.py"
fi
printf '%s  %s\n' \
    04a2a75b29805ab40efe93e202384c365d1d32b9c924c1a4aed56e41249facb0 \
    "$stage/evaluation/evaluation.py" | sha256sum --check --status
uv run --no-project python - "$archive" "$stage" "$task" <<'PY'
import json
import sys
from pathlib import Path
from zipfile import ZipFile

archive, stage, task_id = sys.argv[1], Path(sys.argv[2]), sys.argv[3]
prefix = 'spreadsheetbench-v2/Debugging/'
with ZipFile(archive) as source:
    tasks = json.loads(source.read(prefix + 'dataset.json'))
    task = next(item for item in tasks if item['id'] == task_id)
    for field in ('spreadsheet_path', 'golden_response_path'):
        path = task[field]
        (stage / 'staged' / Path(path).name).write_bytes(source.read(prefix + path))
        task[field] = 'raw/' + Path(path).name
(stage / 'data/Debugging/dataset.json').write_text(json.dumps([task]))
PY

task_json="$stage/data/Debugging/dataset.json"
input_file=$(jq -r '.[0].spreadsheet_path | split("/") | last' "$task_json")
reference_file=$(jq -r '.[0].golden_response_path | split("/") | last' "$task_json")
inputs=("$stage/staged/$input_file" "$stage/staged/$reference_file")
controls=(noop positive-control)
conversion=$(mktemp -d "$stage/recalculated.XXXXXX")
if [[ -n "$repair" || -n "$repair_file" ]]; then
    mkdir -p "$stage/candidate"
    candidate="$stage/staged/${task}_output.xlsx"
    if [[ -n "$repair" ]]; then
        uv run --no-project --with 'openpyxl==3.1.5' \
            python "$repair" "$stage/staged/$input_file" "$candidate"
    elif [[ ! "$repair_file" -ef "$candidate" ]]; then
        cp "$repair_file" "$candidate"
    fi
    inputs+=("$candidate")
    controls+=(candidate)
fi
env LD_LIBRARY_PATH="${SOFFICE_LIBRARY_PATH:-}" "$office" "-env:UserInstallation=file://$stage/profile" \
    --headless --convert-to 'xlsx:Calc MS Excel 2007 XML' --outdir "$conversion" \
    "${inputs[@]}"
for workbook in "${inputs[@]}"; do
    cp "$conversion/${workbook##*/}" "$stage/data/Debugging/raw/"
done

cp "$stage/data/Debugging/raw/$input_file" "$stage/noop/${task}_output.xlsx"
cp "$stage/data/Debugging/raw/$reference_file" "$stage/positive-control/${task}_output.xlsx"
if [[ -n "$repair" || -n "$repair_file" ]]; then
    cp "$stage/data/Debugging/raw/${task}_output.xlsx" "$stage/candidate/"
fi
cd "$stage"
for control in "${controls[@]}"; do
    uv run --no-project --with 'openpyxl==3.1.5' --with 'tqdm==4.67.1' \
        python evaluation/evaluation.py --model "$control" --dataset Debugging --outputs-dir "$stage/$control"
done
jq -e '.accuracy == 1' results/Debugging/positive-control_Debugging__regression.json >/dev/null
for control in "${controls[@]}"; do
    jq -e '.missing_outputs == 0' "results/Debugging/${control}_Debugging__regression.json" >/dev/null
    jq --arg model "$control" '{model:$model,accuracy,regression_accuracy,modification_accuracy,missing_outputs}' \
        "results/Debugging/${control}_Debugging__regression.json"
done
