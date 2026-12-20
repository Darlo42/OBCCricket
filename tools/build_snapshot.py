"""Rebuild the OBC dashboard's embedded data from Cricket Draw 26-27.xlsx.
Usage: python3 build_snapshot.py <workbook.xlsx> <page.html> <out.html> "<label>"
Replaces the <script type="application/json" id="snap">…</script> block in page.html."""
import sys, json, re, datetime
from openpyxl import load_workbook
wbp, page, out, label = sys.argv[1:5]
wb = load_workbook(wbp, data_only=True, read_only=True)
def txt(v):
    if v is None: return ''
    if isinstance(v, datetime.datetime): return f'{v.day}/{v.month}/{v.year}'
    if isinstance(v, datetime.time): return f"{(v.hour-1)%12+1}:{v.minute:02d} {'am' if v.hour<12 else 'pm'}"
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()
snap = {'_label': label}
for name in ('Fixtures', 'Prems', 'Champs', 'Gators'):
    if name not in wb.sheetnames: continue
    rows = [[txt(v) for v in r] for r in wb[name].iter_rows(min_row=1, min_col=1, values_only=True)]
    while rows and not any(rows[-1]): rows.pop()
    snap[name] = [r[:max([i+1 for i,c in enumerate(r) if c] or [0])] for r in rows]
html = open(page, encoding='utf-8').read()
# read_artifact can hand back the page inside a viewer wrapper: keep only the real document
i = html.find('<!DOCTYPE html>')
if i > 0:
    html = html[i:]
    j = html.find('</html>')
    html = html[:j + 7] + '\n'
blob = json.dumps(snap, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')
new, n = re.subn(r'(<script type="application/json" id="snap">).*?(</script>)', lambda m: m.group(1) + blob + m.group(2), html, count=1, flags=re.S)
assert n == 1, 'snapshot block not found'
open(out, 'w', encoding='utf-8').write(new)
print('ok', {k: len(v) for k, v in snap.items() if k != '_label'})
