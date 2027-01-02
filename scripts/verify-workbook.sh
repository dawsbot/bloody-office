#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
if [ -z "$host" ]; then
    echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
    exit 1
fi
if [ -n "${SHEETS_KEEP_WORK:-}" ]; then work=$SHEETS_KEEP_WORK; mkdir -p "$work"; else work=$(mktemp -d); trap 'rm -rf "$work"' EXIT; fi
export BLOOD_NO_VERDICT_CACHE=1
unset SHEETS_PROBE_IN SHEETS_PROBE_OUT SHEETS_EDIT_OUT SHEETS_EDITED
ext=xlsx
case ${1:-} in
    "") probe='Excel workbook round trip'; runner=verify-workbook.ps1 ;;
    --pivots) probe='Excel pivot axes round trip'; runner=verify-pivots.ps1 ;;
    --slicers) probe='Excel slicers round trip'; runner=verify-slicers.ps1 ;;
    --slicers2) probe='Excel slicers2 round trip'; runner=verify-slicers2.ps1 ;;
    --print) probe='Excel print setup round trip'; runner=verify-print.ps1 ;;
    --fonts) probe='Excel font round trip'; runner=verify-fonts.ps1 ;;
    --tabs) probe='Excel tabs round trip'; runner=verify-tabs.ps1 ;;
    --themes) probe='Excel themes round trip'; runner=verify-themes.ps1 ;;
    --theme-fonts) probe='Excel theme fonts round trip'; runner=verify-theme-fonts.ps1 ;;
    --sheet-views) probe='Excel sheet views round trip'; runner=verify-sheet-views.ps1 ;;
    --break-preview) probe='Excel page break preview round trip'; runner=verify-break-preview.ps1 ;;
    --windows) probe='Excel workbook windows round trip'; runner=verify-windows.ps1 ;;
    --styles) probe='Excel cell styles round trip'; runner=verify-styles.ps1 ;;
    --split) probe='Excel split panes round trip'; runner=verify-split.ps1 ;;
    --wordart) probe='Excel WordArt round trip'; runner=verify-wordart.ps1 ;;
    --smartart) probe='Excel SmartArt round trip'; runner=verify-smartart.ps1 ;;
    --shape-format) probe='Excel shape format round trip'; runner=verify-shape-format.ps1 ;;
    --protection) probe='Excel workbook protection round trip'; runner=verify-protection.ps1 ;;
    --table-shift) probe='Excel table cell shifts round trip'; runner=verify-table-shift.ps1 ;;
    --clear-rules) probe='Excel cleared conditional formats round trip'; runner=verify-clear-rules.ps1 ;;
    --names) probe='Excel named formulas round trip'; runner=verify-names.ps1 ;;
    --what-if) probe='Excel what-if round trip'; runner=verify-what-if.ps1 ;;
    --external-cache) probe='Excel embedded external cache round trip'; runner=verify-external-cache.ps1 ;;
    --connections) probe='Excel connection properties round trip'; runner=verify-connections.ps1 ;;
    --xml-maps) probe='Excel XML maps round trip'; runner=verify-xml-maps.ps1 ;;
    --spans) probe='Desktop Excel 3D arrays, reductions and invalid combinations'; runner=verify-spans.ps1 ;;
    --moves) probe='Excel moved sheets round trip'; runner=verify-moves.ps1 ;;
    --chart-groups) probe='Excel chart groups round trip'; runner=verify-chart-groups.ps1 ;;
    --combo-chart) probe='Excel combo chart round trip'; runner=verify-combo-chart.ps1 ;;
    --sort) probe='Excel custom sort round trip'; runner=verify-sort.ps1 ;;
    --lines) probe='Excel structural edits round trip'; runner=verify-lines.ps1 ;;
    --table-lines) probe='Excel table lines round trip'; runner=verify-table-lines.ps1 ;;
    --trim) probe='Excel trim references round trip'; runner=verify-trim.ps1 ;;
    --range-filter) probe='Excel worksheet filter round trip'; runner=verify-range-filter.ps1 ;;
    --filter-lines) probe='Excel filtered table lines round trip'; runner=verify-filter-lines.ps1 ;;
    --implicit) probe='Excel implicit intersection round trip'; runner=verify-implicit.ps1 ;;
    --comparisons) probe='Excel comparison filters round trip'; runner=verify-comparisons.ps1 ;;
    --feature-lines) probe='Excel structural layout round trip'; runner=verify-feature-lines.ps1 ;;
    --ranking) probe='Excel ranking filters round trip'; runner=verify-ranking.ps1 ;;
    --merge-lines) probe='Excel merged lines round trip'; runner=verify-merge-lines.ps1 ;;
    --elements) probe='Excel chart elements round trip'; runner=verify-elements.ps1 ;;
    --line-defaults) probe='Excel line defaults round trip'; runner=verify-line-defaults.ps1 ;;
    --order) probe='Excel series order round trip'; runner=verify-order.ps1 ;;
    --notes) probe='Excel notes round trip'; runner=verify-notes.ps1 ;;
    --links) probe='Excel cell links round trip'; runner=verify-links.ps1 ;;
    --multi-lines) probe='Excel bulk structural edits round trip'; runner=verify-multi-lines.ps1 ;;
    --filter-area-lines) probe='Excel worksheet filter lines round trip'; runner=verify-filter-area-lines.ps1 ;;
    --note-lines) probe='Excel note lines round trip'; runner=verify-note-lines.ps1 ;;
    --paste-validation) probe='Excel paste validation round trip'; runner=verify-paste-validation.ps1 ;;
    --what-if-lines) probe='Excel what-if lines round trip'; runner=verify-what-if-lines.ps1 ;;
    --chart-source) probe='Excel chart source round trip'; runner=verify-chart-source.ps1 ;;
    --paste-notes) probe='Excel clipboard annotations round trip'; runner=verify-paste-notes.ps1 ;;
    --cell-metadata) probe='Excel cell metadata round trip'; runner=verify-cell-metadata.ps1 ;;
    --chart-type) probe='Excel chart type round trip'; runner=verify-chart-type.ps1 ;;
    --chart-3d) probe='Excel 3D chart source round trip'; runner=verify-chart-3d.ps1 ;;
    --bubble) probe='Excel bubble chart round trip'; runner=verify-bubble.ps1 ;;
    --cut-rules) probe='Excel cut rules round trip'; runner=verify-cut-rules.ps1 ;;
    --circles) probe='Excel invalid data circles round trip'; runner=verify-circles.ps1 ;;
    --cut-names) probe='Excel cut names round trip'; runner=verify-cut-names.ps1 ;;
    --go-to-special) probe='Excel Go To Special rules round trip'; runner=verify-go-to-special.ps1 ;;
    --scoped-names) probe='Excel scoped names round trip'; runner=verify-scoped-names.ps1 ;;
    --series-style) probe='Excel series style round trip'; runner=verify-series-style.ps1 ;;
    --number-masks) probe='Excel number mask round trip'; runner=verify-number-masks.ps1 ;;
    --trendlines) probe='Excel trendline round trip'; runner=verify-trendlines.ps1 ;;
    --text-cells) probe='Excel text cells round trip'; runner=verify-text-cells.ps1 ;;
    --chart-bounds) probe='Excel chart bounds round trip'; runner=verify-chart-bounds.ps1 ;;
    --constant-cells) probe='Excel constant cells round trip'; runner=verify-constant-cells.ps1 ;;
    --go-to-cells) probe='Excel Go To Special cells round trip'; runner=verify-go-to-cells.ps1 ;;
    --go-to-dependencies) probe='Excel Go To Special dependencies round trip'; runner=verify-go-to-dependencies.ps1 ;;
    --chart-labels) probe='Excel chart labels round trip'; runner=verify-chart-labels.ps1 ;;
    --trend-types) probe='Excel trend types round trip'; runner=verify-trend-types.ps1 ;;
    --general-entry) probe='Excel inferred formats round trip'; runner=verify-general-entry.ps1 ;;
    --chart-position) probe='Excel chart position round trip'; runner=verify-chart-position.ps1 ;;
    --error-checking) probe='Excel Error Checking round trip'; runner=verify-error-checking.ps1 ;;
    --watches) probe='Excel watches round trip'; runner=verify-watches.ps1 ;;
    --date-system) probe='Excel 1904 workbook round trip'; runner=verify-date-system.ps1 ;;
    --embedded-charts) probe='Excel embedded charts round trip'; runner=verify-embedded-charts.ps1 ;;
    --duplicate-chart) probe='Excel duplicate chart round trip'; runner=verify-duplicate-chart.ps1 ;;
    --delete-chart) probe='Excel delete chart round trip'; runner=verify-delete-chart.ps1 ;;
    --outlines) probe='Excel outlines round trip'; runner=verify-outlines.ps1 ;;
    --error-patterns) probe='Excel error patterns round trip'; runner=verify-error-patterns.ps1 ;;
    --shared) probe='Excel shared formulas round trip'; runner=verify-shared.ps1 ;;
    --charts) probe='Excel chart edits round trip'; runner=verify-charts.ps1 ;;
    --date-groups) probe='Excel date groups round trip'; runner=verify-date-groups.ps1 ;;
    --stock-surface) probe='Excel stock and surface round trip'; runner=verify-stock-surface.ps1 ;;
    --chartex) probe='Excel chartex round trip'; runner=verify-chartex.ps1 ;;
    --filled-map) probe='Excel filled map round trip'; runner=verify-filled-map.ps1 ;;
    --data-model) probe='Excel Data Model round trip'; runner=verify-data-model.ps1 ;;
    --native-pivots) probe='Excel native pivot refresh round trip'; runner=verify-native-pivots.ps1 ;;
    --pivotchart) probe='Excel PivotChart round trip'; runner=verify-pivotchart.ps1 ;;
    --rule-imports) probe='Excel imported conditional formats round trip'; runner=verify-rule-imports.ps1 ;;
    --rule-edits) probe='Excel edited imported conditional formats round trip'; runner=verify-rule-edits.ps1 ;;
    --xlsb) probe='Excel binary workbook round trip'; runner=verify-xlsb.ps1 ;;
    --xls) probe='Excel xls round trip'; runner=verify-xls.ps1; ext=xls ;;
    --xlam) probe='Excel add-in xlam round trip'; runner=verify-xlam.ps1; ext=xlam ;;
    --activex) probe='Excel ActiveX controls round trip'; runner=verify-activex.ps1 ;;
    --cse) probe='Excel legacy array formulas round trip'; runner=verify-array-formulas.ps1 ;;
    *) echo "Usage: $0 [--sheet-views|--cse|--xml-maps|--break-preview|--windows|--styles|--split|--wordart|--protection|--chartex|--filled-map|--data-model|--stock-surface|--pivots|--tabs|--themes|--theme-fonts|--charts|--slicers|--slicers2|--fonts|--date-groups|--native-pivots|--pivotchart|--rule-imports|--rule-edits|--xls|--xlam|--names|--what-if|--print|--external-cache|--connections|--spans|--shared|--error-patterns|--outlines|--delete-chart|--duplicate-chart|--embedded-charts|--date-system|--watches|--error-checking|--chart-position|--general-entry|--trend-types|--chart-labels|--go-to-dependencies|--go-to-cells|--constant-cells|--chart-bounds|--text-cells|--trendlines|--number-masks|--series-style|--scoped-names|--go-to-special|--cut-names|--circles|--cut-rules|--bubble|--chart-3d|--chart-type|--cell-metadata|--paste-notes|--chart-source|--what-if-lines|--paste-validation|--note-lines|--filter-area-lines|--multi-lines|--links|--notes|--order|--line-defaults|--elements|--merge-lines|--ranking|--feature-lines|--comparisons|--implicit|--filter-lines|--range-filter|--trim|--table-lines|--lines|--sort|--moves|--chart-groups|--combo-chart|--xlsb|--table-shift|--clear-rules|--activex|--smartart|--shape-format]" >&2; exit 2 ;;
esac
SHEETS_PROBE_OUT="$work/input.$ext" blood test -k "$probe"
verify_excel_package() {
python3 - "$host" "$work" "$runner" "$1" "$ext" <<'PY'
import base64
from pathlib import Path
import subprocess
import sys

work = Path(sys.argv[2])
ext = sys.argv[5]
payload = base64.b64encode((work / f"input.{ext}").read_bytes()).decode()
lines = ["& {", "try {", f"$edited = {int(sys.argv[4])}", f"$payload = '{payload}'"]
lines.extend((Path("scripts") / sys.argv[3]).read_text().splitlines())
lines.extend(["} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }", "}", "", ""])
cmd = ["ssh", "-T", "-o", "BatchMode=yes", "-o", "StrictHostKeyChecking=yes",
       "-o", "ConnectTimeout=10", "--", sys.argv[1],
       "powershell.exe -NoLogo -NoProfile -NonInteractive -Command -"]
result = subprocess.run(cmd, input="\n".join(lines).encode(), stdout=subprocess.PIPE, timeout=180)
saved = work / f"saved.{ext}"
saved.unlink(missing_ok=True)
for line in result.stdout.decode(errors="replace").splitlines():
    if line.startswith("OUTPUT "):
        saved.write_bytes(base64.b64decode(line[7:], validate=True))
    else:
        print(line)
if result.returncode or not saved.exists():
    sys.exit("Windows Excel workbook verification failed")
PY
}
verify_excel_package 0
if [ "$runner" = verify-links.ps1 ] || [ "$runner" = verify-delete-chart.ps1 ] || [ "$runner" = verify-duplicate-chart.ps1 ] || [ "$runner" = verify-embedded-charts.ps1 ] || [ "$runner" = verify-chart-position.ps1 ] || [ "$runner" = verify-trend-types.ps1 ] || [ "$runner" = verify-chart-labels.ps1 ] || [ "$runner" = verify-trendlines.ps1 ] || [ "$runner" = verify-chart-bounds.ps1 ] || [ "$runner" = verify-series-style.ps1 ] || [ "$runner" = verify-bubble.ps1 ] || [ "$runner" = verify-chart-3d.ps1 ] || [ "$runner" = verify-chart-type.ps1 ] || [ "$runner" = verify-chart-source.ps1 ] || [ "$runner" = verify-order.ps1 ] || [ "$runner" = verify-line-defaults.ps1 ] || [ "$runner" = verify-elements.ps1 ] || [ "$runner" = verify-range-filter.ps1 ] || [ "$runner" = verify-table-lines.ps1 ] || [ "$runner" = verify-charts.ps1 ] || [ "$runner" = verify-shared.ps1 ]; then
    SHEETS_PROBE_IN="$work/saved.$ext" SHEETS_EDIT_OUT="$work/input.$ext" blood test -k "$probe"
    verify_excel_package 1
    export SHEETS_EDITED=1
fi
SHEETS_PROBE_IN="$work/saved.$ext" blood test -k "$probe"
