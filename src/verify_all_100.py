import json, re

t1 = open('D:/parmatmapanchvinshika/reference/નમો_દંસણસ્સ_ભાગ_૧_પુસ્તક.txt', encoding='utf-8').read()
t2 = open('D:/parmatmapanchvinshika/reference/નમો_દંસણસ્સ_ભાગ_૨_પુસ્તક.txt', encoding='utf-8').read()
full = re.sub(r'[\s।॥\d०-९\-\'\‘\’\"\“\”\.,;:\(\)\[\]=]+', '', t1 + t2)

data = json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_patha_25.json', encoding='utf-8'))
not_found = []
for item in data:
    for kind in ('mula_pathas', 'tika_pathas'):
        for i, e in enumerate(item[kind], 1):
            p = re.sub(r'[\s।॥\d०-९\-\'\‘\’\"\“\”\.,;:\(\)\[\]=]+', '', e['patha'])
            probe = p[:22]
            if probe not in full:
                not_found.append((item['num'], kind, i, e['source'], e['patha']))

print('Total checked: 100, Not verbatim in Namo Dansanassa:', len(not_found))
for x in not_found:
    print(' ', x[0], x[1], x[2], '|', x[3], '|', repr(x[4][:70]))
