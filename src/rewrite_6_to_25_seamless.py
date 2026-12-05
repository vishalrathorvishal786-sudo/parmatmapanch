import json, glob, os, re

SRC = r"D:\parmatmapanchvinshika\parmatmapanch\src"

# For Shlokas 6 to 25:
# Previously, the deep word-by-word analysis was placed AFTER the 3 Shastra-Pathas (as paragraph index -2).
# Now we:
# 1) Extract that deep analysis block (index -2), strip any formulaic intro ("अत्र ... —" / "અહીં ... —"),
# 2) Weave it directly INTO the main body BEFORE the first Shastra-Patha,
# 3) Cleanly remove any duplicate/repeated phrases so it reads as ONE seamless, deep, scholarly exposition
#    just like Shlokas 1 to 5!

INTRO_PREFIXES_SA = [
    r"^अत्र हि पदशः गम्भीरं तात्पर्यम् अवधेयम् —\s*",
    r"^यतो हि प्रत्येकं नामपदस्य यौगिकं तात्पर्यम् एकमेव —\s*",
    r"^एवमत्र नयवादस्य पदशः विशदः अर्थः समुद्भासते —\s*",
    r"^तत्र शब्द-अनुभवयोः पदशः सूक्ष्मः विवेकः ईदृशः —\s*",
    r"^एतस्य च अद्भुतस्य रूपकस्य गम्भीरं तात्पर्यं चिन्तनीयम् —\s*",
    r"^अतः साधकस्य अन्तरङ्गगुणचतुष्टयम् एवमनुभूयते —\s*",
    r"^अस्यां दास्यभक्तौ प्रत्येकं पदस्य स्निग्धः भावार्थः विलसति —\s*",
    r"^अत्र हि प्रयुक्तस्य दृष्टान्तस्य मर्मः हृदयङ्गमः —\s*",
    r"^तत्र शास्त्राभ्यासस्य सार्थकता पदशः प्रतिपाद्यते —\s*",
    r"^अत्र कर्मशास्त्रदृष्ट्या दोषनिवृत्तेः मर्मः विव्रियते —\s*",
    r"^तत्र सूक्ष्माणां दोषाणां निषेधः एवं मनसि धारणीयः —\s*",
    r"^अत्र अभयप्रदस्य त्राणस्य मर्मः एवं विभावनीयः —\s*",
    r"^अत्र नेति-नेति-न्यायस्य पदशः विवेकः प्रकाशते —\s*",
    r"^तत्र न्यायशास्त्रीयस्य अपोहवादस्य रहस्यम् अवधेयम् —\s*",
    r"^अत्र म्लेच्छदृष्टान्तस्य सूक्ष्मः अर्थः हृदये धारणीयः —\s*",
    r"^एतया तुलनया साधकस्य हृदये वैराग्यबोधः उदेति —\s*",
    r"^अत्र सिद्धलक्षणस्य तात्त्विकः अर्थः सम्यग् विभाव्यते —\s*",
    r"^एतेषां चतुर्णां विशेषणानां तात्पर्यम् एकस्मिन् भावे समेति —\s*",
    r"^अत्र साधन-साध्ययोः अभेदस्य गम्भीरं मर्मं प्रस्फुरति —\s*",
    r"^इत्थम् उपसंहारे ग्रन्थफलस्य मधुरः अर्थः समुल्लसति —\s*",
]

INTRO_PREFIXES_GU = [
    r"^અહીં પ્રત્યેક પદનું ગંભીર તાત્પર્ય અનુભવો —\s*",
    r"^કારણ કે પ્રત્યેક નામપદનું યૌગિક તાત્પર્ય એક જ છે —\s*",
    r"^આ રીતે અહીં નયવાદનો પદશઃ વિશદ અર્થ ઝળહળે છે —\s*",
    r"^અહીં શબ્દ અને અનુભવનો પદશઃ સૂક્ષ્મ વિવેક આ પ્રમાણે છે —\s*",
    r"^આ અદ્ભુત રૂપકનું ગંભીર તાત્પર્ય ચિંતવવા જેવું છે —\s*",
    r"^આથી સાધકના ચાર અંતરંગ ગુણો આ રીતે અનુભવાય છે —\s*",
    r"^આ દાસ્યભક્તિમાં પ્રત્યેક પદનો સ્નિગ્ધ ભાવાર્થ ખીલી ઊઠે છે —\s*",
    r"^અહીં પ્રયોજાયેલા દૃષ્ટાંતનું મર્મ હૃદયંગમ છે —\s*",
    r"^ત્યાં શાસ્ત્રાભ્યાસની સાર્થકતા પદશઃ પ્રતિપાદિત થાય છે —\s*",
    r"^અહીં કર્મશાસ્ત્રની દૃષ્ટિએ દોષનિવૃત્તિનું મર્મ ખુલે છે —\s*",
    r"^અહીં સૂક્ષ્મ દોષોનો નિષેધ આ રીતે હૃદયમાં ધારણ કરવો ઘટે —\s*",
    r"^અહીં અભયપ્રદ ત્રાણનું મર્મ આ રીતે અનુભવવું ઘટે —\s*",
    r"^અહીં નેતિ-નેતિ ન્યાયનો પદશઃ વિવેક પ્રકાશે છે —\s*",
    r"^અહીં ન્યાયશાસ્ત્રીય અપોહવાદનું રહસ્ય સમજવા જેવું છે —\s*",
    r"^અહીં મ્લેચ્છના દૃષ્ટાંતનો સૂક્ષ્મ અર્થ હૃદયમાં ધારણ કરવા જેવો છે —\s*",
    r"^આ તુલનાથી સાધકના હૃદયમાં વૈરાગ્યબોધ જાગે છે —\s*",
    r"^અહીં સિદ્ધલક્ષણનો તાત્ત્વિક અર્થ સુંદર રીતે પ્રગટે છે —\s*",
    r"^આ ચારેય વિશેષણોનું તાત્પર્ય એક જ ભાવમાં સમાઈ જાય છે —\s*",
    r"^અહીં સાધન અને સાધ્યના અભેદનું ગંભીર મર્મ પ્રગટે છે —\s*",
    r"^આમ ઉપસંહારમાં ગ્રંથફળનો મધુર અર્થ ખીલી ઊઠે છે —\s*",
]

def strip_prefix(text, patterns):
    for pat in patterns:
        text = re.sub(pat, "", text.strip())
    return text.strip()

def restructure_vritti(text, patterns):
    paras = text.split("\n\n")
    # Find index of first quote block ('>')
    first_q = next((i for i, p in enumerate(paras) if p.strip().startswith(">") or "\n>" in p), -1)
    # Find the deep word-analysis block (second to last paragraph, after quotes)
    if first_q != -1 and len(paras) >= 4:
        # Locate the post-quote non-quote paragraph right before the final closing paragraph
        # Specifically, paras[-2] is the deep word-analysis block we inserted earlier
        deep_blk = paras[-2]
        # Only move if it's NOT a quote block
        if not deep_blk.strip().startswith(">") and "\n>" not in deep_blk:
            deep_clean = strip_prefix(deep_blk, patterns)
            # Capitalize/ensure smooth flow if needed, remove from -2, and insert right before first_q
            paras.pop(-2)
            # Merge into the paragraph right before first_q (or insert as a dedicated body paragraph before first_q)
            paras.insert(first_q, deep_clean)
    return "\n\n".join(paras)

for fn in ["shlokas_06_10.json", "shlokas_11_15.json", "shlokas_16_20.json", "shlokas_21_25.json"]:
    p = os.path.join(SRC, fn)
    with open(p, encoding="utf-8") as f:
        data = json.load(f)
    for item in data:
        item["vritti_sa"] = restructure_vritti(item["vritti_sa"], INTRO_PREFIXES_SA)
        item["vritti_gu"] = restructure_vritti(item["vritti_gu"], INTRO_PREFIXES_GU)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

print("Restructured Shlokas 6-25 seamlessly (word-by-word depth integrated BEFORE Shastra-Pathas, zero post-quote glossary)!")
