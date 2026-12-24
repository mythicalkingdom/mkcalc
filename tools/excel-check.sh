#!/bin/sh
# What the real Excel makes of .xlsx files:  tools/excel-check.sh results-dir file.xlsx ...
#
# Uses the Windows VM of the MKPresent project (a sibling checkout, or $MKPRESENT): its shared folder, its guest agent script
# and its scheduled task "mkpresent-render", whose script runs a probe.ps1 found in the share. Needs the VM running with a
# user logged in at its console, and nothing else being rendered. MKPresent's files in the share are put back afterwards.
# In results-dir: mkcalc-excel.log (charts, series, axes, trend lines Excel found), a PNG per chart, and each file as
# Excel saves it again (mkcalc-<name>-resaved.xlsx).  PROBE names another script to run in place of excel-check.ps1,
# WAIT how many times two seconds to wait for it.
set -eu
here=$(cd "$(dirname "$0")" && pwd)
P=${MKPRESENT:-$here/../../mkpresent}
VM=${GUEST:-RDPWindows-pptx}
share=$P/vmshare
[ $# -ge 2 ] || { echo "use: $0 results-dir file.xlsx ..."; exit 2; }
res=$1; shift
[ -x "$P/tools/guest-ps.sh" ] || { echo "MKPresent is not at $P (set MKPRESENT)"; exit 1; }
[ "$(virsh domstate "$VM" 2>/dev/null)" = running ] || { echo "$VM is not running"; exit 1; }
[ ! -e "$share/in/probe.ps1" ] || { echo "there is already a probe.ps1 in $share/in"; exit 1; }
mkdir -p "$res"
keep=$(mktemp -d)
restore() {
  rm -f "$share"/in/probe.ps1 "$share"/in/mkcalc-* "$share"/out/mkcalc-*
  for f in "$keep"/in/*; do [ -e "$f" ] && mv "$f" "$share/in/"; done
  [ -e "$keep/render.log" ] && cp -p "$keep/render.log" "$share/out/"
  rm -rf "$keep"
}
trap restore EXIT
trap 'exit 1' INT TERM
mkdir "$keep/in"
for f in "$share"/in/*; do [ -e "$f" ] && mv "$f" "$keep/in/"; done      # or they would be rendered again
[ -e "$share/out/render.log" ] && cp -p "$share/out/render.log" "$keep/"
rm -f "$share/out/render.log"
for f in "$@"; do
  n=$(basename "$f"); n=${n#mkcalc-}
  cp "$f" "$share/in/mkcalc-$n"
done
cp "${PROBE:-$here/excel-check.ps1}" "$share/in/probe.ps1"
GUEST=$VM "$P/tools/guest-ps.sh" 'Start-ScheduledTask -TaskName "mkpresent-render"' 30 > /dev/null 2>&1
i=0
while [ $i -lt ${WAIT:-120} ] && ! grep -q "^done" "$share/out/render.log" 2>/dev/null; do sleep 2; i=$((i + 1)); done
cp "$share"/out/mkcalc-* "$res/" 2>/dev/null || { echo "nothing came back from the VM"; exit 1; }
cat "$res/mkcalc-excel.log"
! grep -q FAILED "$res/mkcalc-excel.log"
