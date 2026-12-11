#!/usr/bin/env bash
# Runs every reader and writer, each in its own process, and prints a tab-separated table:
# library, median ms, fastest ms, MB allocated per run, peak working set MB, checksum or file size.
#
#   ./run.sh <dir with excel-saved.xlsx/.xlsb/.xls> [runs]
#
# Make the input with `dotnet run -c Release --project ExcelRs.Bench -- gen <dir>`, then open it in
# Excel and save it as excel-saved.xlsx, .xlsb and .xls, so every library reads files Excel wrote.
set -euo pipefail
dir=$1
runs=${2:-5}
here=$(cd "$(dirname "$0")" && pwd)
dotnet build -c Release "$here/ExcelRs.Bench" >/dev/null
bench_dll="$here/ExcelRs.Bench/bin/Release/net8.0/ExcelRs.Bench.dll"
bench() { dotnet "$bench_dll" "$@"; }

echo "## read .xlsx (1M cells)"
for lib in excelrs excelrs-rows sylvan exceldatareader miniexcel openxml-sax epplus closedxml npoi; do
  bench read $lib "$dir/excel-saved.xlsx" "$runs" || echo "$lib failed"
done
echo "## read .xlsb"
for lib in excelrs excelrs-rows sylvan exceldatareader; do
  bench read $lib "$dir/excel-saved.xlsb" "$runs" || echo "$lib failed"
done
echo "## read .xls"
for lib in excelrs excelrs-rows sylvan exceldatareader npoi; do
  bench read $lib "$dir/excel-saved.xls" "$runs" || echo "$lib failed"
done
echo "## write .xlsx (1M cells)"
for lib in excelrs spreadcheetah largexlsx openxml-sax miniexcel epplus npoi-sxssf closedxml; do
  bench write $lib "$dir/out-$lib.xlsx" 100000 "$runs" || echo "$lib failed"
done
