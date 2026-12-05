import json, glob

files = sorted(glob.glob('D:/parmatmapanchvinshika/parmatmapanch/src/shlokas_*.json'))
out = []
for f in files:
    for item in json.load(open(f, encoding='utf-8')):
        v = item['vritti_sa']
        paras = [p.strip() for p in v.split('\n\n') if p.strip() and not p.strip().startswith('>')]
        out.append(f"=== SHLOKA {item['num']} ===")
        for idx, p in enumerate(paras):
            # print sentences or chunks
            out.append(f"  P{idx}: {p[:220]}")
            if len(p) > 220:
                out.append(f"      ... {p[-180:]}")
open('D:/parmatmapanchvinshika/parmatmapanch/src/vritti_anchors.txt', 'w', encoding='utf-8').write('\n'.join(out))
print('Wrote vritti_anchors.txt, lines:', len(out))
