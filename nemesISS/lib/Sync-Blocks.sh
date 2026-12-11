#!/usr/bin/env bash
# Purpose: copy every lib/<Name>.block.ps1 into each nemesISS script between its
# "# >>> <Name> block" and "# <<< <Name> block" markers (indentation kept), and ensure UTF-8 BOM.
# A script without the markers for a block does not use that block and is left alone.
set -euo pipefail
DIR="$(cd "$(dirname "$0")/.." && pwd)"
python3 - "$DIR" <<'PY'
import sys, pathlib, re
d = pathlib.Path(sys.argv[1])
blocks = {p.name[:-len('.block.ps1')]: p.read_text(encoding='utf-8-sig').strip('\n')
          for p in sorted((d/'lib').glob('*.block.ps1'))}
for f in sorted(d.glob('*.ps1')):
    s = f.read_text(encoding='utf-8-sig')
    orig, used = s, []
    for name, block in blocks.items():
        pat = re.compile(r'^([ \t]*)# >>> ' + re.escape(name) + r' block.*?# <<< ' + re.escape(name) + r' block[^\n]*', re.S | re.M)
        m = pat.search(s)
        if not m:
            continue
        ind = m.group(1)
        new = '\n'.join((ind + l) if l.strip() else '' for l in block.split('\n'))
        s = s[:m.start()] + new + s[m.end():]
        used.append(name)
    f.write_bytes(b'\xef\xbb\xbf' + s.encode('utf-8'))
    print(f'{f.name}: {", ".join(used) or "no blocks"}{" (changed)" if s != orig else ""}')
PY
