#!/usr/bin/env bash
# Purpose: copy lib/IisLogLocation.block.ps1 into every NemesIIS script between the >>> / <<< IisLogLocation markers and ensure UTF-8 BOM.
set -euo pipefail
DIR="$(cd "$(dirname "$0")/.." && pwd)"
python3 - "$DIR" <<'PY'
import sys, pathlib, re
d = pathlib.Path(sys.argv[1])
block = (d/'lib'/'IisLogLocation.block.ps1').read_text(encoding='utf-8-sig').strip('\n')
for f in sorted(d.glob('*.ps1')):
    s = f.read_text(encoding='utf-8-sig')
    pat = re.compile(r'^([ \t]*)# >>> IisLogLocation block.*?# <<< IisLogLocation block[^\n]*', re.S | re.M)
    m = pat.search(s)
    if not m:
        print(f'{f.name}: no markers, skipped'); continue
    ind = m.group(1)
    new = '\n'.join((ind + l) if l.strip() else '' for l in block.split('\n'))
    s2 = s[:m.start()] + new + s[m.end():]
    f.write_bytes(b'\xef\xbb\xbf' + s2.encode('utf-8'))
    print(f'{f.name}: block synced{" (changed)" if s2 != s else ""}')
PY
