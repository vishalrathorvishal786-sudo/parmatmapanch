import json, glob, re

files = sorted(glob.glob('D:/parmatmapanchvinshika/parmatmapanch/src/shlokas_*.json'))
yasho_hits = []
avagraha_hits = []
for f in files:
    for s in json.load(open(f, encoding='utf-8')):
        n = s['num']
        for fld in ('avataranika_sa', 'vritti_sa', 'avataranika_gu', 'vritti_gu'):
            txt = s[fld]
            for m in re.finditer(r'.{0,25}यशोविजय.{0,25}|.{0,25}યશોવિજય.{0,25}', txt):
                yasho_hits.append((n, fld, m.group(0)))
        for fld in ('avataranika_sa', 'vritti_sa'):
            for line in s[fld].splitlines():
                if line.strip().startswith('>'): continue
                if 'ऽ' in line:
                    for m in re.finditer(r'\S*ऽ\S*', line):
                        avagraha_hits.append((n, fld, m.group(0)))

print('Yashovijay mentions:', len(yasho_hits))
for x in yasho_hits[:30]:
    print(' ', x)
print('Avagraha in prose (non-quote):', len(avagraha_hits))
for x in avagraha_hits[:25]:
    print(' ', x)
