import json, re, docx, pymupdf

doc = docx.Document('D:/parmatmapanchvinshika/parmatmapanch/reference/Paramjyoti_Panchavimshatika_Tika_Vistarit (1).docx')
docx_txt = '\n'.join(p.text for p in doc.paragraphs)

pdf = pymupdf.open('D:/parmatmapanchvinshika/paramjyotipanch/Param_Jyoti_Panchavimshatika_Complete.pdf')
pdf_txt = '\n'.join(page.get_text() for page in pdf)

pj_norm = re.sub(r'[\W\d_]+', '', docx_txt + '\n' + pdf_txt)

data = json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_patha_25.json', encoding='utf-8'))
overlaps = []
for item in data:
    for kind in ('mula_pathas', 'tika_pathas'):
        for idx, e in enumerate(item[kind], 1):
            p = re.sub(r'[\W\d_]+', '', e['patha'])
            for start in range(0, max(1, len(p) - 18), 6):
                chunk = p[start:start+18]
                if len(chunk) >= 18 and chunk in pj_norm:
                    overlaps.append((item['num'], kind, idx, e['source'], chunk, e['patha'][:65]))
                    break

print('Paramjyoti DOCX chars:', len(docx_txt), '| PDF pages:', len(pdf), '| PDF chars:', len(pdf_txt))
print('Total Sakshi Pathas checked: 100')
print('Overlaps found:', len(overlaps))
for o in overlaps:
    print(' ', o[0], o[1], o[2], '|', o[3], '|', o[4], '|', repr(o[5]))
