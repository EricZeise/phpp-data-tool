#!/bin/bash
#
# PHPP Round-Trip Evaluation Script
#
# Reads a filled PHPP workbook → JSON → writes into a template → reads back → compares.
#
# Usage:
#   ./roundtrip-test.sh <source.xlsx> <template.xlsx>
#
# Example:
#   ./roundtrip-test.sh "Data/PHPP_EN_V10.6_Example.xlsx" "Data/PHPP_EN_V10.6_ExampleTest.xlsx"
#

set -e

if [ $# -ne 2 ]; then
    echo "Usage: $0 <source.xlsx> <template.xlsx>"
    echo ""
    echo "  source.xlsx    Filled PHPP workbook to read from"
    echo "  template.xlsx  Blank/base PHPP workbook to write into"
    echo ""
    echo "Example:"
    echo "  $0 \"Data/PHPP_EN_V10.6_Example.xlsx\" \"Data/PHPP_EN_V10.6_ExampleTest.xlsx\""
    exit 1
fi

SOURCE="$1"
TEMPLATE="$2"

# Work from the script's directory
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# Validate inputs exist
if [ ! -f "$SOURCE" ]; then
    echo "Error: Source file not found: $SOURCE"
    exit 1
fi
if [ ! -f "$TEMPLATE" ]; then
    echo "Error: Template file not found: $TEMPLATE"
    exit 1
fi

# Derive filenames from the source name
SOURCE_BASE=$(basename "$SOURCE" .xlsx)
TIMESTAMP=$(date +%Y%m%d_%H%M%S)
OUTPUT_DIR="records/roundtrip_${TIMESTAMP}"
mkdir -p "$OUTPUT_DIR"

STEP1_JSON="$OUTPUT_DIR/step1_read_source.json"
STEP2_XLSX="$OUTPUT_DIR/step2_populated.xlsx"
STEP3_JSON="$OUTPUT_DIR/step3_read_back.json"
REPORT="$OUTPUT_DIR/comparison_report.txt"

# Activate venv
source "$SCRIPT_DIR/.venv/bin/activate"

# All output goes to both console and the report file
exec > >(tee "$REPORT") 2>&1

echo "=========================================="
echo "  PHPP Round-Trip Evaluation"
echo "=========================================="
echo ""
echo "  Source:   $SOURCE"
echo "  Template: $TEMPLATE"
echo "  Output:   $OUTPUT_DIR/"
echo ""

# Step 1: Read source PHPP → JSON
echo "Step 1: Reading source PHPP → JSON..."
phpp-tool read "$SOURCE" -o "$STEP1_JSON" 2>/dev/null
echo "  → $STEP1_JSON"
echo ""

# Step 2: Write JSON → template
echo "Step 2: Writing JSON → template..."
phpp-tool write "$STEP1_JSON" "$TEMPLATE" -o "$STEP2_XLSX" 2>/dev/null
echo "  → $STEP2_XLSX"
echo ""

# Step 3: Read populated workbook back → JSON
echo "Step 3: Reading populated workbook → JSON..."
phpp-tool read "$STEP2_XLSX" -o "$STEP3_JSON" 2>/dev/null
echo "  → $STEP3_JSON"
echo ""

# Step 4: Compare
echo "Step 4: Comparing..."
echo ""

python3 -c "
import json
import sys

with open('$STEP1_JSON') as f:
    original = json.load(f)
with open('$STEP3_JSON') as f:
    roundtrip = json.load(f)

def diff_dicts(d1, d2, path=''):
    diffs = []
    all_keys = sorted(set(list(d1.keys()) + list(d2.keys())))
    for k in all_keys:
        p = f'{path}.{k}' if path else k
        if k not in d1:
            diffs.append({'type': 'added', 'path': p, 'rt_val': d2[k]})
        elif k not in d2:
            diffs.append({'type': 'missing', 'path': p, 'orig_val': d1[k]})
        elif isinstance(d1[k], dict) and isinstance(d2[k], dict):
            diffs.extend(diff_dicts(d1[k], d2[k], p))
        elif isinstance(d1[k], list) and isinstance(d2[k], list):
            if len(d1[k]) != len(d2[k]):
                diffs.append({'type': 'list_len', 'path': p, 'orig': len(d1[k]), 'rt': len(d2[k])})
            for i in range(min(len(d1[k]), len(d2[k]))):
                if isinstance(d1[k][i], dict) and isinstance(d2[k][i], dict):
                    diffs.extend(diff_dicts(d1[k][i], d2[k][i], f'{p}[{i}]'))
                elif d1[k][i] != d2[k][i]:
                    if isinstance(d1[k][i], (int,float)) and isinstance(d2[k][i], (int,float)):
                        if abs(d1[k][i] - d2[k][i]) < 1e-10:
                            diffs.append({'type': 'float_precision', 'path': f'{p}[{i}]'})
                        else:
                            diffs.append({'type': 'value', 'path': f'{p}[{i}]', 'orig': d1[k][i], 'rt': d2[k][i]})
                    else:
                        diffs.append({'type': 'value', 'path': f'{p}[{i}]', 'orig': d1[k][i], 'rt': d2[k][i]})
        elif d1[k] != d2[k]:
            if isinstance(d1[k], (int,float)) and isinstance(d2[k], (int,float)):
                if abs(d1[k] - d2[k]) < 1e-10:
                    diffs.append({'type': 'float_precision', 'path': p})
                else:
                    diffs.append({'type': 'value', 'path': p, 'orig': d1[k], 'rt': d2[k]})
            else:
                diffs.append({'type': 'value', 'path': p, 'orig': d1[k], 'rt': d2[k]})
    return diffs

diffs = diff_dicts(original, roundtrip)

# Count original fields (approximate)
def count_fields(d, depth=0):
    n = 0
    for k, v in d.items():
        if isinstance(v, dict):
            n += count_fields(v, depth+1)
        elif isinstance(v, list):
            for item in v:
                if isinstance(item, dict):
                    n += count_fields(item, depth+1)
                else:
                    n += 1
        else:
            n += 1
    return n

total_fields = count_fields(original)

# Build report
lines = []
lines.append('==========================================')
lines.append('  PHPP Round-Trip Comparison Report')
lines.append('==========================================')
lines.append('')
lines.append(f'Source JSON:     $STEP1_JSON')
lines.append(f'Round-trip JSON: $STEP3_JSON')
lines.append('')
lines.append(f'Total fields in source:   {total_fields:,}')
lines.append(f'Total differences found:  {len(diffs)}')
if total_fields > 0:
    match_pct = (1 - len(diffs) / total_fields) * 100
    lines.append(f'Match rate:               {match_pct:.1f}%')
lines.append('')

# Categorize
from collections import Counter
cats = Counter(d['type'] for d in diffs)

lines.append('--- Differences by category ---')
lines.append('')
cat_labels = {
    'value': 'Value differences',
    'float_precision': 'Float rounding (< 1e-10)',
    'list_len': 'List length differences',
    'missing': 'Fields in source but not round-trip',
    'added': 'Fields in round-trip but not source',
}
for cat, count in cats.most_common():
    label = cat_labels.get(cat, cat)
    lines.append(f'  {label:40s} {count:>5}')
lines.append('')

# List length diffs
ll = [d for d in diffs if d['type'] == 'list_len']
if ll:
    lines.append('--- List length differences ---')
    lines.append('')
    for d in ll:
        lines.append(f'  {d[\"path\"]:40s} {d[\"orig\"]:>4} rows → {d[\"rt\"]:>4} rows')
    lines.append('')

# Row shifts vs real value diffs
row_diffs = [d for d in diffs if d['type'] == 'value' and '_row' in d['path']]
real_diffs = [d for d in diffs if d['type'] == 'value' and '_row' not in d['path']]

if row_diffs or real_diffs:
    lines.append('--- Value differences breakdown ---')
    lines.append('')
    lines.append(f'  Row position shifts (_row):             {len(row_diffs):>5}')
    lines.append(f'  Actual data value differences:          {len(real_diffs):>5}')
    lines.append('')

if real_diffs:
    # Group by top-level worksheet key
    by_ws = {}
    for d in real_diffs:
        ws = d['path'].split('.')[0]
        by_ws.setdefault(ws, []).append(d)

    lines.append('--- Actual data differences by worksheet ---')
    lines.append('')
    for ws in sorted(by_ws.keys()):
        ws_diffs = by_ws[ws]
        lines.append(f'  {ws}: {len(ws_diffs)} differences')
        for d in ws_diffs[:5]:
            ov = json.dumps(d.get('orig'))[:40]
            rv = json.dumps(d.get('rt'))[:40]
            short_path = d['path'][len(ws)+1:]
            lines.append(f'    {short_path:45s} {ov} → {rv}')
        if len(ws_diffs) > 5:
            lines.append(f'    ... and {len(ws_diffs)-5} more')
        lines.append('')

if not diffs:
    lines.append('  *** PERFECT MATCH — no differences found ***')
    lines.append('')

report_text = '\n'.join(lines)
print(report_text)
"

echo ""
echo "Report saved to: $REPORT"
echo "All output files in: $OUTPUT_DIR/"
