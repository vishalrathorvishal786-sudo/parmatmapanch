import json, re

corpus = json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/namo_corpus.json', encoding='utf-8'))
excluded = set(json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/paramjyoti_excluded.json', encoding='utf-8')))

def is_clean(v):
    c = re.sub(r'[\s।॥\d०-९]+', '', v['verse'])
    if len(c) < 20:
        return False
    for ex in excluded:
        if ex in c or c[:20] in ex:
            return False
    return True

clean_corpus = [v for v in corpus if is_clean(v)]
print('Clean non-Paramjyoti verses:', len(clean_corpus))

themes = {
    1: ['ज्योति', 'परमात्म', 'निरंजन', 'निरञ्जन', 'स्वयंभू', 'परमेष्ठी', 'अज', 'सनातन'],
    2: ['विज्ञान', 'आनन्द', 'आनंद', 'शुद्धबुद्ध', 'शुद्ध', 'स्वभाव', 'ब्रह्म'],
    3: ['अविद्या', 'विकार', 'शिवपद', 'सर्वग', 'शक्ति', 'व्यक्ति'],
    4: ['वाचो', 'वाणी', 'मनसो', 'स्वानुभूति', 'अनुभव', 'स्वसंवेदन'],
    5: ['स्पर्श', 'गन्ध', 'रस', 'वर्ण', 'चिन्मात्र', 'अरूपी', 'अमूर्त'],
    6: ['माधुर्य', 'गुणौघ', 'अवक्तव्य', 'अनिर्वचनीय', 'स्तवन', 'स्तोत्र'],
    7: ['बुद्ध', 'जिन', 'शंभु', 'शम्भु', 'ब्रह्मा', 'नामभेद', 'वीतराग'],
    8: ['नय', 'समुद्र', 'सागर', 'कल्लोल', 'अनेकान्त', 'निश्चय', 'व्यवहार'],
    9: ['शब्द', 'निर्विकल्प', 'नयपद्धति', 'अनुभव', 'कल्पना'],
    10: ['शास्त्र', 'रसास्वाद', 'अनुभव', 'क्षीर', 'तत्त्व', 'श्रुत'],
    11: ['जितेन्द्रिय', 'क्रोध', 'दान्त', 'शुभाशय', 'मार्ग', 'मोक्षमार्ग'],
    12: ['मुमुक्षु', 'सेवक', 'भक्ति', 'प्रभु', 'दया', 'समता'],
    13: ['नाममात्र', 'ज्ञानमार्ग', 'अन्ध', 'भास्कर', 'सूर्य', 'दृप्त'],
    14: ['श्रम', 'शास्त्र', 'ध्यातव्य', 'उपास्य', 'निरञ्जन', 'ज्ञान'],
    15: ['अन्तराय', 'मिथ्यात्व', 'हास्य', 'रति', 'भय', 'जुगुप्सा', 'गति'],
    16: ['शोक', 'काम', 'अज्ञान', 'अविरति', 'निद्रा', 'जागर'],
    17: ['रागद्वेष', 'त्राण', 'शरण', 'भय', 'स्वप्न', 'जाग्रत'],
    18: ['उपाधि', 'जन्म', 'जरा', 'निषेध', 'नेति', 'मृत्यु'],
    19: ['व्यावृत्ति', 'सिद्धान्त', 'निर्वाच्य', 'अनिर्वचनीय', 'अतद्'],
    20: ['सिद्धसुख', 'उपमा', 'जिन', 'सिद्ध', 'अवक्तव्य', 'अनुपम'],
    21: ['सुरासुर', 'सुख', 'सिद्ध', 'इन्द्र', 'अनन्त', 'तृप्ति'],
    22: ['अदेह', 'दर्शनज्ञान', 'उपयोग', 'निरामय', 'मूर्ति', 'आकाल'],
    23: ['लोकाग्र', 'सिद्धशिला', 'स्वभाव', 'भवप्रपञ्च', 'अवगाहन', 'मुक्ता'],
    24: ['भ्रमरी', 'ध्यान', 'तन्मय', 'परमात्मत्व', 'कीट', 'लक्ष्य'],
    25: ['समाहित', 'निभृत', 'आनन्द', 'यशोविजय', 'ध्यान', 'फल']
}

out = []
for num, kws in themes.items():
    scored = []
    for v in clean_corpus:
        blob = v['verse'] + ' ' + v['before'] + ' ' + v['after']
        score = sum(1 for k in kws if k in blob)
        if score > 0:
            scored.append((score, v))
    scored.sort(key=lambda x: -x[0])
    out.append(f'=== SHLOKA {num} (matches: {len(scored)}) ===')
    for sc, v in scored[:12]:
        out.append(f"  [{sc} | P{v['part']} L{v['line']}] {v['verse']}")
        if v['before']:
            out.append(f"     PRE: {v['before'][:130]}")
        if v['after']:
            out.append(f"     POST: {v['after'][:130]}")

open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_candidates.txt', 'w', encoding='utf-8').write('\n'.join(out))
print('Wrote sakshi_candidates.txt, lines:', len(out))
