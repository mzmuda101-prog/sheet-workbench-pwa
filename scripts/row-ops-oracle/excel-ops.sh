#!/bin/bash
# Wyrocznia Excela: każda operacja na świeżej kopii fixture.xlsx, zapis na miejscu.
cd /private/tmp/swb-excel-check/rowops || exit 1
run() { # nazwa, arkusz, polecenie AppleScript na zmiennej rg
  local name=$1 sheet=$2 addr=$3 cmd=$4
  rm -f "op-$name.xlsx"; cp fixture.xlsx "op-$name.xlsx"
  open -a "Microsoft Excel" "op-$name.xlsx"
  for i in $(seq 1 30); do
    osascript -e 'tell application "Microsoft Excel" to return name of workbooks' 2>/dev/null | grep -q "op-$name.xlsx" && break; sleep 0.5
  done
  local out
  out=$(osascript -e 'with timeout of 40 seconds' -e 'tell application "Microsoft Excel"' \
    -e "set wb to workbook \"op-$name.xlsx\"" -e "set rg to range \"$addr\" of worksheet \"$sheet\" of wb" \
    -e 'try' -e "$cmd" -e 'set r to "ok"' -e 'on error e' -e 'set r to "ERR " & e' -e 'end try' \
    -e 'save wb' -e 'close wb saving no' -e 'return r' -e 'end tell' -e 'end timeout' 2>&1)
  echo "$name: $out"
}
I='insert into range rg shift shift down'
D='delete range rg shift shift up'
IC='insert into range rg shift shift to right'
DC='delete range rg shift shift to left'
run ins-r5x2 Dane 5:6 "$I"
run del-r5x2 Dane 5:6 "$D"
run del-r2 Dane 2:2 "$D"
run ins-r2 Dane 2:2 "$I"
run ins-r13 Dane 13:13 "$I"
run del-r12 Dane 12:12 "$D"
run ins-r14 Dane 14:14 "$I"
run del-r9 Dane 9:9 "$D"
run del-r7 Dane 7:7 "$D"
run del-r1 Dane 1:1 "$D"
run del-r3x12 Dane 3:14 "$D"
run ins-cC Dane C:C "$IC"
run del-cC Dane C:C "$DC"
run del-cK Dane K:K "$DC"
run ins-cL Dane L:L "$IC"
run del-cKM Dane K:M "$DC"
run ins-cA Dane A:A "$IC"
run del-cG Dane G:G "$DC"
run ins-rInne Inne 3:3 "$I"
