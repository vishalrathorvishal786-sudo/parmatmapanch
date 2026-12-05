import json, glob, re, subprocess, html as html_mod

files = sorted(glob.glob('D:/parmatmapanchvinshika/parmatmapanch/src/shlokas_*.json'))

# Rule 8 & 11 mappings
sa_name_map = [
    ('महोपाध्यायः श्रीमद्यशोविजयगणिः', 'महोपाध्यायवर्याः'),
    ('महोपाध्यायश्रीयशोविजयगणिनापि', 'महोपाध्यायवर्यैरपि'),
    ('महोपाध्यायश्रीयशोविजयगणिना', 'महोपाध्यायवर्यैः'),
    ('श्रीमद्यशोविजयगणिना', 'महोपाध्यायवर्यैः'),
    ('श्रीमद्यशोविजयगणिनः', 'महोपाध्यायवर्याणाम्'),
    ('श्रीमद्यशोविजयगणिः', 'महोपाध्यायवर्याः'),
]

gu_name_map = [
    ('મહોપાધ્યાય શ્રીમદ્ યશોવિજયગણિએ', 'મહોપાધ્યાયવર્યે'),
    ('મહોપાધ્યાય શ્રી યશોવિજયગણિએ', 'મહોપાધ્યાયવર્યે'),
    ('મહોપાધ્યાય શ્રી યશોવિજયજીએ', 'મહોપાધ્યાયવર્યે'),
    ('મહોપાધ્યાય શ્રીમદ્ યશોવિજયગણિ', 'મહોપાધ્યાયવર્ય'),
    ('મહોપાધ્યાય શ્રી યશોવિજયગણિ', 'મહોપાધ્યાયવર્ય'),
    ('શ્રી યશોવિજયજીની', 'મહોપાધ્યાયવર્યની'),
]

# Pluralization for verbs/participles governed by महोपाध्यायवर्याः / ग्रन्थकारः / कविवरः
plural_verbs = [
    ('समुद्भावयति—', 'समुद्भावयन्ति—'),
    ('समुदीरयति—', 'समुदीरयन्ति—'),
    ('समुपस्थापयति—', 'समुपस्थापयन्ति—'),
    ('प्रकटीकरोति—', 'प्रकटीकुर्वन्ति—'),
    ('समुद्गिरति—', 'समुद्गिरन्ति—'),
    ('निबध्नाति।', 'निबध्नन्ति।'),
    ('गुम्फयति—', 'गुम्फयन्ति—'),
    ('प्रदर्शयति—', 'प्रदर्शयन्ति—'),
    ('प्रतिपादयति—', 'प्रतिपादयन्ति—'),
    ('विशदयति—', 'विशदयन्ति—'),
    ('प्रणयति—', 'प्रणयन्ति—'),
    ('प्रस्तौति—', 'प्रस्तुवन्ति—'),
    ('स्तुवन् ', 'स्तुवन्तः '),
    ('कुर्वन् ', 'कुर्वन्तः '),
    ('प्रणयन् ', 'प्रणयन्तः '),
    ('समुपस्थापयन् ', 'समुपस्थापयन्तः '),
    ('दर्शयन् ', 'दर्शयन्तः '),
    ('प्रतिपादयन् ', 'प्रतिपादयन्तः '),
    ('उद्घोषयन् ', 'उद्घोषयन्तः '),
    ('कथयन् ', 'कथयन्तः '),
    ('प्रणीयते।', 'प्रणयन्ति।'),
]

# Visarga Sandhi helpers (Rule 10 A, B, C)
VOICED_CONS = set('गघङजझञडढणदधधनबभमयरलवह')
VOWELS = set('अआइईउऊऋॠऌएऐओऔ')
R_WORDS = {'पुनः', 'प्रातः', 'अन्तः', 'बहिः', 'आविः', 'प्रादुः', 'निः', 'दुः', 'स्वः', 'अहोः'}

def apply_visarga_sandhi(text, shloka_num, fld, sandhi_logs, skipped_logs):
    lines = text.split('\n')
    out_lines = []
    for line in lines:
        if line.strip().startswith('>'):
            out_lines.append(line)
            continue
        # Tokenize by spaces preserving markdown bold ** carefully
        tokens = line.split(' ')
        new_tokens = list(tokens)
        for i in range(len(new_tokens) - 1):
            w1 = new_tokens[i]
            w2 = new_tokens[i+1]
            # Strip trailing ** for inspection, keep it for re-attach
            w1_clean = w1.rstrip('*')
            w1_stars = w1[len(w1_clean):]
            w2_clean = w2.lstrip('*‘“')
            if not w1_clean.endswith('ः') or not w2_clean:
                continue
            ch2 = w2_clean[0]
            # Check if w1_clean is in R_WORDS
            if w1_clean in R_WORDS or any(w1_clean.endswith(rw) for rw in ('पुनः', 'अन्तः', 'बहिः')):
                continue
            # Rule 10C: अः + अ -> DO NOT sandhi (would need avagraha ऽ)
            # Check char before ः
            if len(w1_clean) >= 2:
                prev = w1_clean[-2]
                is_aa = (prev == 'ा')
                is_short_a = (prev not in 'ािीुूृॄॢेैोौ्')
                if is_short_a and ch2 == 'अ':
                    skipped_logs.append((shloka_num, fld, f"{w1} {w2}", "अः + अ (अवग्रह-वर्जन नियम 10C)"))
                    continue
                # Rule 10A: सः / एषः + consonant (non-vowel) -> drop visarga
                if w1_clean in ('सः', 'एषः', '**सः', '**एषः') and ch2 not in VOWELS and ('\u0915' <= ch2 <= '\u0939'):
                    rep = w1_clean[:-1] + w1_stars
                    sandhi_logs.append((shloka_num, fld, f"{w1} {w2}", f"{rep} {w2}", "नियम 10A (सः/एषः लोप)"))
                    new_tokens[i] = rep
                    continue
                # Rule 10A: -आः + voiced consonant or vowel -> drop visarga
                if is_aa and (ch2 in VOICED_CONS or ch2 in VOWELS):
                    rep = w1_clean[:-1] + w1_stars
                    sandhi_logs.append((shloka_num, fld, f"{w1} {w2}", f"{rep} {w2}", "नियम 10A (आः + घोष/स्वर लोप)"))
                    new_tokens[i] = rep
                    continue
                # Rule 10B: short-अ + ः + voiced consonant -> ओ (उत्व सन्धि)
                if is_short_a and (ch2 in VOICED_CONS):
                    rep = w1_clean[:-1] + 'ो' + w1_stars
                    sandhi_logs.append((shloka_num, fld, f"{w1} {w2}", f"{rep} {w2}", "नियम 10B (अः + घोष → ओ)"))
                    new_tokens[i] = rep
                    continue
        out_lines.append(' '.join(new_tokens))
    return '\n'.join(out_lines)

def wrap_shloka_words(vritti_sa, shloka_txt, shloka_num, wrap_logs):
    # Extract stems/words from shloka_txt
    raw_words = re.findall(r'[\u0900-\u097F]{2,}', shloka_txt)
    stems = set()
    for w in raw_words:
        stems.add(w)
        if len(w) >= 4:
            stems.add(w[:-1])
            stems.add(w[:-2])
    paras = vritti_sa.split('\n\n')
    out_paras = []
    for p_idx, p in enumerate(paras):
        if p.strip().startswith('>') or p_idx == 0:
            out_paras.append(p)
            continue
        def repl(m):
            inner = m.group(1)
            if inner.startswith('‘') or inner.startswith("'") or len(inner) > 45:
                return m.group(0)
            # check if inner matches any shloka word/stem
            inner_clean = re.sub(r'[।॥,\s]+', '', inner)
            if any(st in inner_clean for st in stems if len(st) >= 3):
                wrap_logs.append((shloka_num, inner, f"‘{inner}’"))
                return f"**‘{inner}’**"
            return m.group(0)
        new_p = re.sub(r'\*\*([^*]+)\*\*', repl, p)
        out_paras.append(new_p)
    return '\n\n'.join(out_paras)

name_logs = []
verb_logs = []
wrap_logs = []
sandhi_logs = []
skipped_logs = []

for f in files:
    data = json.load(open(f, encoding='utf-8'))
    for s in data:
        num = s['num']
        # 1. Rule 8 & 11 in Sanskrit fields
        for fld in ('avataranika_sa', 'vritti_sa'):
            txt = s[fld]
            for old, new in sa_name_map:
                if old in txt:
                    cnt = txt.count(old)
                    txt = txt.replace(old, new)
                    name_logs.append((num, fld, old, new, cnt))
            if fld == 'avataranika_sa' or 'महोपाध्यायवर्याः' in txt:
                for old_v, new_v in plural_verbs:
                    if old_v in txt:
                        cnt = txt.count(old_v)
                        txt = txt.replace(old_v, new_v)
                        verb_logs.append((num, fld, old_v.strip(), new_v.strip(), cnt))
            s[fld] = txt
        # Gujarati name updates
        for fld in ('avataranika_gu', 'vritti_gu'):
            txt = s[fld]
            for old, new in gu_name_map:
                if old in txt:
                    cnt = txt.count(old)
                    txt = txt.replace(old, new)
                    name_logs.append((num, fld, old, new, cnt))
            s[fld] = txt
        # 2. Rule 6: Wrap original shloka words in ‘...’ inside vritti_sa
        s['vritti_sa'] = wrap_shloka_words(s['vritti_sa'], s['shloka'], num, wrap_logs)
        # 3. Rule 10: Visarga Sandhi A, B, C
        for fld in ('avataranika_sa', 'vritti_sa'):
            s[fld] = apply_visarga_sandhi(s[fld], num, fld, sandhi_logs, skipped_logs)
    json.dump(data, open(f, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

print(f"Name updates: {sum(x[4] for x in name_logs)} | Verb pluralizations: {sum(x[4] for x in verb_logs)}")
print(f"Shloka words wrapped in ‘...’: {len(wrap_logs)}")
print(f"Visarga Sandhi applied: {len(sandhi_logs)} | Skipped (Rule 10C avagraha avoidance): {len(skipped_logs)}")

# Write Detailed Correction Report
rep = [
    "# श्री परमात्मपञ्चविंशतिका — समग्र संशोधन एवं सन्धि-रिपोर्ट",
    "",
    "## सारांश (Summary of All Applied Corrections)",
    f"- **१. शीर्षक-संशोधन (नियम १–५, ९):** `संस्कृत अवतरणिका` → `अवतरणिका`, `मूल संस्कृत श्लोकः` → `मूल श्लोकः`, `ગુર્જર કાવ્ય (દોહરો)` → `ગુર્જર કાવ્ય`, `સરળ ભાવાનુવાદ` → `યશોરશ્મિ ભાવાનુવાદ`, `संस्कृत वृत्तिः (अन्वयार्थ-क्रमेण)` → `परमरसवृत्तिः`, `અવતરણિકાનો ગુજરાતી અનુવાદ` → `અવતરણિકાનો અનુવાદ`।",
    f"- **२. साधना-प्रयोग बोल्ड (नियम ७):** सभी २५ श्लोकों के ७५ साधना प्रयोगों में क्रमांक व प्रयोग-नाम को पूर्णतः **Bold** किया गया।",
    f"- **३. सम्मानसूचक नाम एवं आदरार्थ बहुवचन (नियम ८ व ११):** `श्रीमद्यशोविजयगणिः` के स्थान पर `महोपाध्यायवर्याः / महोपाध्यायवर्यैः` कुल **{sum(x[4] for x in name_logs)}** स्थानों पर तथा कृदन्त-क्रियापद बहुवचन कुल **{sum(x[4] for x in verb_logs)}** स्थानों पर।",
    f"- **४. मूल श्लोक पदों का ‘...’ अंकन (नियम ६):** मुख्य संस्कृत वृत्ति में कुल **{len(wrap_logs)}** स्थानों पर मूल श्लोक के पदों को `‘...’` में लिया गया।",
    f"- **५. विसर्ग सन्धि (नियम १० A व B):** कुल **{len(sandhi_logs)}** स्थानों पर विसर्ग लोप (१०A) व उत्व सन्धि (१०B) लागू की गई।",
    f"- **६. अवग्रह-वर्जन (नियम १० C):** कुल **{len(skipped_logs)}** स्थानों पर `अः + अ` की स्थिति में अवग्रह (`ऽ`) से बचने हेतु सन्धि जानबूझकर नहीं की गई।",
    "",
    "---",
    "## १. नाम-परिवर्तन एवं बहुवचन क्रियापद सूची",
    "| श्लोक | क्षेत्र | पूर्व रूप | संशोधित रूप | संख्या |",
    "|---:|---|---|---|---:|"
]
for n, fld, old, new, cnt in name_logs + verb_logs:
    rep.append(f"| {n} | {fld} | {old} | {new} | {cnt} |")

rep += [
    "",
    "## २. विसर्ग सन्धि किए गए स्थान (नियम १० A व B)",
    "| श्लोक | क्षेत्र | पूर्व पाठ | सन्धि-युक्त पाठ | नियम |",
    "|---:|---|---|---|---|"
]
for n, fld, old, new, rule in sandhi_logs:
    rep.append(f"| {n} | {fld} | {old} | {new} | {rule} |")

rep += [
    "",
    "## ३. अवग्रह-वर्जन हेतु सन्धि-रहित रखे गए स्थान (नियम १० C)",
    "| श्लोक | क्षेत्र | पाठ-अंश | कारण |",
    "|---:|---|---|---|"
]
for n, fld, txt, reason in skipped_logs:
    rep.append(f"| {n} | {fld} | {txt} | {reason} |")

rep_md = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Correction_Report.md'
open(rep_md, 'w', encoding='utf-8').write('\n'.join(rep))
print("Saved Correction Report MD:", rep_md)
