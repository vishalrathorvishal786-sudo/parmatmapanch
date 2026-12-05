import json, re

corpus = json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/namo_corpus.json', encoding='utf-8'))
excluded = set(json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/paramjyoti_excluded.json', encoding='utf-8')))

def clean(v):
    c = re.sub(r'[\s।॥\d०-९]+', '', v['verse'])
    return len(c) >= 20 and not any(ex in c or c[:20] in ex for ex in excluded)

cc = [v for v in corpus if clean(v)]
queries = {
    'Q6_madhurya_stotra': ['मधुर', 'माधुर्य', 'अवक्तव्य', 'स्तोत्र', 'गुण', 'रस'],
    'Q7_nama_bheda': ['बुद्ध', 'जिन', 'शङ्कर', 'शिव', 'ब्रह्म', 'नाम', 'वीतराग'],
    'Q8_naya_sagara': ['नय', 'समुद्र', 'सागर', 'अनेकान्त', 'निश्चय', 'व्यवहार'],
    'Q13_andha_surya': ['अन्ध', 'सूर्य', 'भास्कर', 'उलूक', 'आदित्य', 'रवि', 'दृष्टि'],
    'Q15_16_17_kashaya_bhaya': ['भय', 'शोक', 'काम', 'राग', 'द्वेष', 'मिथ्यात्व', 'क्रोध', 'निद्रा'],
    'Q20_23_siddha_uttara': ['सिद्ध', 'लोकाग्र', 'उत्तराध्ययन', 'सब्बे सरा', 'सुख', 'अनन्त', 'अदेह'],
    'Q24_25_dhyana_samadhi': ['ध्यान', 'समाधि', 'तन्मय', 'आनन्द', 'भक्ति', 'लीन']
}
out = []
for name, kws in queries.items():
    hits = []
    for v in cc:
        blob = v['verse'] + ' ' + v['before'] + ' ' + v['after']
        s = sum(1 for k in kws if k in blob)
        if s >= 2:
            hits.append((s, v))
    hits.sort(key=lambda x: -x[0])
    out.append(f'=== {name} ({len(hits)}) ===')
    for s, v in hits[:10]:
        out.append(f"  [{s}|P{v['part']}L{v['line']}] {v['verse']}")
        if v['before']:
            out.append(f"    PRE: {v['before'][:110]}")
        if v['after']:
            out.append(f"    POST: {v['after'][:110]}")
open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_extra.txt', 'w', encoding='utf-8').write('\n'.join(out))
print('Wrote sakshi_extra.txt, lines:', len(out))
