#!/bin/bash
# Usage: tools/ingest/build_decks.sh <combo> [<combo> ...]   combo = days digits, e.g. 1, 2, 3, 12, 123, all
# Builds Essentials+Full ERM decks for all 5 districts (ERMDAY=<combo>) into /tmp/ermout and base64s them into decks/.
# Naming: single day -> d<N>; multi-day -> c<last day> (12 -> c2, 123 -> c3); all -> days present in control room.
cd /home/claude
for k in "$@"; do
  ERMDAY=$k python3 ermbuild.py | tail -1; ERMDAY=$k python3 fullbuild.py | tail -1; ERMDAY=$k python3 ermbuild.py ALL | tail -1
  n=$k; [ "$k" = all ] && n=$(ERMDAY=all python3 -c "import ermbuild;print(ermbuild.DAY)" | tail -1)
  t=d$n; [ ${#n} -gt 1 ] && t=c${n: -1}
  base64 -w0 /tmp/ermout/ALL_d${n}_ess_dec.pptx > kohat-sia-dashboard/decks/ALL_${t}_ess_dec.pptx.txt
  for D in HANGU KARAK KOHAT KURRAM ORAKZAI; do
    base64 -w0 /tmp/ermout/${D}_d${n}_ess_dec.pptx > kohat-sia-dashboard/decks/${D}_${t}_ess_dec.pptx.txt
    base64 -w0 /tmp/ermout/${D}_d${n}_full_dec.pptx > kohat-sia-dashboard/decks/${D}_${t}_dec.pptx.txt
  done
done
