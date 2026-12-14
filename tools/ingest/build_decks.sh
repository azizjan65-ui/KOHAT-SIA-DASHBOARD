#!/bin/bash
# Usage: tools/ingest/build_decks.sh <combo> [<combo> ...]   combo = days digits, e.g. 1, 2, 3, 12, 123, all
# Builds Essentials+Full ERM decks for the 5 districts plus the Kohat Division deck (ERMDAY=<combo>) into /tmp/ermout and base64s them into decks/.
# Campaign variants (ERMCMP): sep-nov (default, 3 campaigns), sep (NID Dec vs SNID Sep), nov (NID Dec vs SNID Nov).
# Naming: single day -> d<N>; multi-day -> c<last day> (12 -> c2, 123 -> c3); variant suffix _sep / _nov.
cd /home/claude
for k in "$@"; do
  n=$k; [ "$k" = all ] && n=$(ERMDAY=all python3 -c "import ermbuild;print(ermbuild.DAY)" | tail -1)
  t=d$n; [ ${#n} -gt 1 ] && t=c${n: -1}
  for v in sep-nov sep nov; do
    sfx=""; [ "$v" != sep-nov ] && sfx="_$v"
    ERMCMP=$v ERMDAY=$k python3 ermbuild.py | tail -1; ERMCMP=$v ERMDAY=$k python3 fullbuild.py | tail -1
    for D in HANGU KARAK KOHAT KURRAM ORAKZAI; do
      base64 -w0 /tmp/ermout/${D}_d${n}_ess_dec${sfx}.pptx > kohat-sia-dashboard/decks/${D}_${t}_ess_dec${sfx}.pptx.txt
      base64 -w0 /tmp/ermout/${D}_d${n}_full_dec${sfx}.pptx > kohat-sia-dashboard/decks/${D}_${t}_dec${sfx}.pptx.txt
    done
    base64 -w0 /tmp/ermout/ALL_d${n}_ess_dec${sfx}.pptx > kohat-sia-dashboard/decks/ALL_${t}_ess_dec${sfx}.pptx.txt
  done
done
