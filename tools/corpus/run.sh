#!/bin/sh
# The sample workbooks: spreadsheets other people made, kept in sample-corpus/ (not committed; sample-corpus/SOURCES.txt
# says where each came from).  Not part of "make test": run it now and then.
#
#   tools/corpus/run.sh excel   FILE ...   Excel changes some typed-in numbers and writes down what every formula gives
#                                          (needs the virtual machine of tools/excel-check.sh); kept in sample-corpus/expected
#   tools/corpus/run.sh compare            mkcalc's engine types the same numbers into Excel's copy and compares
set -eu
here=$(cd "$(dirname "$0")" && pwd)
top=$(cd "$here/../.." && pwd)
want=$top/sample-corpus/expected
case ${1:-} in
  excel)
    shift
    mkdir -p "$want"
    PROBE=$here/excel.ps1 WAIT=${WAIT:-280} sh "$top/tools/excel-check.sh" "$want" "$@"
    ;;
  compare)
    build=$top/build/corpus
    mkdir -p "$build"
    (cd "$top/mksheet" && fpc -v0 -O2 -Fusrc -Fisrc -FU"$build" -FE"$build" "$here/compare.pas" < /dev/null)
    for v in "$want"/mkcalc-*.values.tsv "$want"/*/mkcalc-*.values.tsv; do
      [ -e "$v" ] || continue
      n=${v%.values.tsv}
      echo "== ${n##*/mkcalc-}"
      timeout 300 "$build/compare" "$n.xlsx" "$n.inputs.tsv" "$v" 2>&1 < /dev/null || echo "  failed ($?)"
    done
    ;;
  *) echo "usage: $0 excel FILE... | compare" >&2; exit 2 ;;
esac
