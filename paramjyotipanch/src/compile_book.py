import json, os, re, html, subprocess
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

BASE = r"D:\parmatmapanchvinshika\paramjyotipanch"
SRC = os.path.join(BASE, "src")

with open(os.path.join(SRC, "front_and_back_matter.json"), encoding="utf-8") as f:
    fm = json.load(f)

DEV_DIGITS = str.maketrans("०१२३४५६७८९", "0123456789")

def parse_md_files():
    files = [
        os.path.join(BASE, "SHLOKAS_01_10.md"),
        os.path.join(BASE, "SHLOKAS_11_15.md"),
        os.path.join(BASE, "SHLOKAS_16_20.md"),
        os.path.join(BASE, "SHLOKAS_21_25.md"),
    ]
    shlokas = []
    for fp in files:
        text = open(fp, encoding="utf-8").read()
        parts = re.split(r"^# श्लोक ", text, flags=re.M)[1:]
        for p in parts:
            header_line = p.split("\n", 1)[0].strip()
            num_str, title = header_line.split(":", 1)
            num = int(num_str.strip().translate(DEV_DIGITS))
            title = title.strip()
            av_sa = p.split("### अवतरणिका")[1].split("### अवतरणिका का अनुवाद")[0].strip()
            av_gu = p.split("### अवतरणिका का अनुवाद")[1].split("### मूल श्लोकः")[0].strip()
            mula = p.split("### मूल श्लोकः")[1].split("### गुर्जर काव्य")[0].strip()
            mula = "\n".join([ln.lstrip("> ").strip() for ln in mula.splitlines() if ln.strip()])
            kavya = p.split("### गुर्जर काव्य")[1].split("### भावानुवाद")[0].strip()
            kavya = "\n".join([ln.lstrip("> ").strip() for ln in kavya.splitlines() if ln.strip()])
            bhav = p.split("### भावानुवाद")[1].split("### परमरसवृत्तिः")[0].strip()
            vr_sa = p.split("### परमरसवृत्तिः")[1].split("### परमरसवृत्ति का अनुवाद")[0].strip()
            vr_gu = p.split("### परमरसवृत्ति का अनुवाद")[1].split("### व्यावहारिक साधना एवं आत्म-चिन्तन खण्ड")[0].strip()
            sadhana_block = p.split("### व्यावहारिक साधना एवं आत्म-चिन्तन खण्ड")[1].split("\n---")[0].strip()

            def extract_list(sec_hdr, next_hdr=None, keep_num_bold=False):
                sub = sadhana_block.split(sec_hdr)[1]
                if next_hdr:
                    sub = sub.split(next_hdr)[0]
                items = []
                for ln in sub.strip().splitlines():
                    ln = ln.strip()
                    if keep_num_bold and re.match(r"^(?:\*\*)?\d+\.\s+", ln):
                        items.append(ln)
                    else:
                        m = re.match(r"^(?:\*\*)?\d+\.\s+(.*)$", ln)
                        if m:
                            items.append(m.group(1).strip())
                return items

            prayog = extract_list("- **૩ સાધના પ્રયોગો:**", "- **૫ આત્મપ્રશ્નો:**", keep_num_bold=True)
            prashna = extract_list("- **૫ આત્મપ્રશ્નો:**", "- **૫ સાધના સૂત્રો:**")
            sutra = extract_list("- **૫ સાધના સૂત્રો:**", None)

            shlokas.append({
                "num": num,
                "title": title,
                "avataranika_sa": av_sa,
                "avataranika_gu": av_gu,
                "shloka": mula,
                "gurjar_kavya": kavya,
                "bhavanuvada": bhav,
                "vritti_sa": vr_sa,
                "vritti_gu": vr_gu,
                "sadhana_prayog": prayog,
                "atmaprashna": prashna,
                "sadhana_sutra": sutra,
            })
    shlokas.sort(key=lambda x: x["num"])
    assert len(shlokas) == 25, f"Expected 25 shlokas, got {len(shlokas)}"
    return shlokas

shlokas = parse_md_files()

# Helper: parse **bold** segments
def parse_bold(text):
    parts = re.split(r"(\*\*.*?\*\*)", text, flags=re.DOTALL)
    out = []
    for p in parts:
        if p.startswith("**") and p.endswith("**") and len(p) >= 4:
            out.append((p[2:-2], True))
        elif p:
            out.append((p, False))
    return out

def add_rich_para(doc, text, font_size=11, color=(30, 30, 35), align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6, space_before=0, bold_all=False, italic_all=False, left_indent=0, line_spacing=1.35):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    for seg, is_b in parse_bold(text):
        r = p.add_run(seg)
        r.font.name = "Nirmala UI"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(*color)
        r.bold = bold_all or is_b
        r.italic = italic_all
    return p

def shade_para(p, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    p._p.get_or_add_pPr().append(shading)

def set_borders(p, color="B8860B", sz="8"):
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="{sz}" w:space="8" w:color="{color}"/></w:pBdr>')
    pPr.append(pBdr)

def render_vritti_docx(doc, text):
    blocks = text.split("\n\n")
    for b in blocks:
        b = b.strip()
        if not b:
            continue
        lines = b.splitlines()
        quote_lines = [ln.lstrip("> ").strip() for ln in lines if ln.strip().startswith(">")]
        non_quote = [ln.strip() for ln in lines if not ln.strip().startswith(">")]
        is_sam = ("समन्वय-सन्देश" in b or "સમન્વય-સંદેશ" in b)
        if is_sam:
            if non_quote:
                add_rich_para(doc, " ".join(non_quote), 11.5, (46, 107, 78), WD_ALIGN_PARAGRAPH.CENTER, 4, 10, bold_all=True)
            if quote_lines:
                ps = add_rich_para(doc, "\n".join(quote_lines), 10.3, (35, 65, 45), WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 2, left_indent=0.15)
                shade_para(ps, "F0F7F4")
                set_borders(ps, "2E6B4E", "12")
        elif non_quote and quote_lines:
            add_rich_para(doc, " ".join(non_quote), 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 4)
            q_text = "\n".join(quote_lines)
            pq = add_rich_para(doc, q_text, 10.5, (25, 25, 85), WD_ALIGN_PARAGRAPH.LEFT, 8, 2, left_indent=0.35)
            shade_para(pq, "F8F5EE")
            set_borders(pq, "8B4513", "12")
        elif quote_lines:
            q_text = "\n".join(quote_lines)
            pq = add_rich_para(doc, q_text, 10.5, (25, 25, 85), WD_ALIGN_PARAGRAPH.LEFT, 8, 2, left_indent=0.35)
            shade_para(pq, "F8F5EE")
            set_borders(pq, "8B4513", "12")
        else:
            add_rich_para(doc, b, 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 6)

# ================= BUILD DOCX =================
doc = Document()
for sec in doc.sections:
    sec.top_margin = Inches(0.8)
    sec.bottom_margin = Inches(0.8)
    sec.left_margin = Inches(0.85)
    sec.right_margin = Inches(0.85)
    sec.different_first_page_header_footer = True
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_pre = fp.add_run("— ")
    run_pre.font.name = "Nirmala UI"
    run_pre.font.size = Pt(9.5)
    run_pre.font.color.rgb = RGBColor(90, 90, 100)
    run = fp.add_run()
    run.font.name = "Nirmala UI"
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(90, 90, 100)
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    run._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
    run_post = fp.add_run(" —")
    run_post.font.name = "Nirmala UI"
    run_post.font.size = Pt(9.5)
    run_post.font.color.rgb = RGBColor(90, 90, 100)

# 1. Title Page
add_rich_para(doc, fm["title_page"]["invocation"], 13, (139, 69, 19), WD_ALIGN_PARAGRAPH.CENTER, 40, 40, bold_all=True)
add_rich_para(doc, fm["title_page"]["author"], 12.5, (40, 40, 80), WD_ALIGN_PARAGRAPH.CENTER, 8, 40, bold_all=True)
if fm["title_page"].get("author_note"):
    add_rich_para(doc, fm["title_page"]["author_note"], 11, (70, 70, 85), WD_ALIGN_PARAGRAPH.CENTER, 16, 0)
add_rich_para(doc, fm["title_page"]["sanskrit_title"], 28, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 16, 0, bold_all=True)
if fm["title_page"].get("subtitle"):
    add_rich_para(doc, fm["title_page"]["subtitle"], 12, (60, 60, 60), WD_ALIGN_PARAGRAPH.CENTER, 12, 0)
doc.add_page_break()

# 2. Prastavana
add_rich_para(doc, fm["prastavana"]["title"], 16, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 14, 0, bold_all=True)
for para in fm["prastavana"]["paragraphs"]:
    add_rich_para(doc, para, 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 10)
doc.add_page_break()

# 3. Granth Pravesh
add_rich_para(doc, fm["granth_pravesh"]["title"], 16, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 14, 0, bold_all=True)
for para in fm["granth_pravesh"]["paragraphs"]:
    add_rich_para(doc, para, 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 10)
doc.add_page_break()

# 4. Vishayanukramanika (TOC)
add_rich_para(doc, "विषयानुक्रमणिका (વિષયાનુક્રમણિકા)", 16, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 14, 0, bold_all=True)
toc_top = [
    f"१. {fm['prastavana']['title']}",
    f"२. {fm['granth_pravesh']['title']}",
    "३. ॥ अथ प्रारभ्यते ॥ (मङ्गलाचरणं एवं ग्रन्थ-प्रवेशः)",
    "४. સંપૂર્ણ ૨૫ શ્લોકો — અલંકારિક શીર્ષક અનુક્રમ :",
]
for t in toc_top:
    add_rich_para(doc, t, 11, (30, 30, 70), WD_ALIGN_PARAGRAPH.LEFT, 4, bold_all=True)
for s in shlokas:
    add_rich_para(doc, f"શ્લોક {s['num']} : {s['title']}", 10, (30, 30, 35), WD_ALIGN_PARAGRAPH.LEFT, 2.5, left_indent=0.2)
add_rich_para(doc, "પરિશિષ્ટ ૧ : મૂળ પરમજ્યોતિ પંચવિંશતિકા (૨૫ શ્લોકો અને ગુજરાતી અર્થ)", 11, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 8, bold_all=True)
add_rich_para(doc, "પરિશિષ્ટ ૨ : પરમજ્યોતિ પંચવિંશતિકા — સંપૂર્ણ ૨૫ ગુર્જર કાવ્ય", 11, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 2, bold_all=True)
if "prashasti" in fm:
    add_rich_para(doc, "॥ प्रशस्तिः ॥ (૧૨ પ્રશસ્તિ શ્લોકો)", 11, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 2, bold_all=True)
doc.add_page_break()

# 4B. Mangalacharana (1 Shloka + Granth Pravesh on 1 page)
if "mangalacharana" in fm:
    add_rich_para(doc, fm["mangalacharana"]["title"], 15, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 10, 4, bold_all=True)
    for m_sh in fm["mangalacharana"]["shlokas"]:
        add_rich_para(doc, m_sh["sa"], 10.5, (25, 25, 90), WD_ALIGN_PARAGRAPH.CENTER, 4, 2)
        add_rich_para(doc, m_sh["gu"], 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 2)
    if "granth_pravesh_sa" in fm["mangalacharana"]:
        add_rich_para(doc, "ग्रन्थ-प्रवेशः", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 3, 6, bold_all=True)
        add_rich_para(doc, fm["mangalacharana"]["granth_pravesh_sa"], 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 6)
    if "granth_pravesh_gu" in fm["mangalacharana"]:
        add_rich_para(doc, "ગ્રંથ-પ્રવેશ અનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 3, 4, bold_all=True)
        add_rich_para(doc, fm["mangalacharana"]["granth_pravesh_gu"], 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 6)
    doc.add_page_break()

# 5. Shlokas 1 to 25
for idx, s in enumerate(shlokas):
    add_rich_para(doc, f"શ્લોક {s['num']}", 11, (139, 69, 19), WD_ALIGN_PARAGRAPH.CENTER, 2, 0, bold_all=True)
    add_rich_para(doc, s["title"], 14, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 10, 0, bold_all=True)

    add_rich_para(doc, "अवतरणिका", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 3, 4, bold_all=True)
    add_rich_para(doc, s["avataranika_sa"], 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 6)

    add_rich_para(doc, "અવતરણિકાનો અનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 3, 2, bold_all=True)
    add_rich_para(doc, s["avataranika_gu"], 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8)

    add_rich_para(doc, "मूल श्लोकः", 11, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 3, 4, bold_all=True)
    p_shl = add_rich_para(doc, s["shloka"], 12.5, (25, 25, 90), WD_ALIGN_PARAGRAPH.CENTER, 8, 2, bold_all=True)
    shade_para(p_shl, "FDF6E3")

    add_rich_para(doc, "ગુર્જર કાવ્ય", 11, (139, 69, 19), WD_ALIGN_PARAGRAPH.CENTER, 3, 4, bold_all=True)
    p_kav = add_rich_para(doc, s["gurjar_kavya"], 11.5, (75, 0, 130), WD_ALIGN_PARAGRAPH.CENTER, 8, 2)
    shade_para(p_kav, "F9F6FF")

    add_rich_para(doc, "ભાવાનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 3, 4, bold_all=True)
    p_bhav = add_rich_para(doc, s["bhavanuvada"], 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 2, left_indent=0.15)
    set_borders(p_bhav, "005A5A", "8")

    add_rich_para(doc, "परमरसवृत्तिः", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 6, bold_all=True)
    render_vritti_docx(doc, s["vritti_sa"])

    add_rich_para(doc, "પરમરસવૃત્તિનો અનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 4, 6, bold_all=True)
    render_vritti_docx(doc, s["vritti_gu"])

    add_rich_para(doc, "વ્યાવહારિક સાધના અને આત્મ-ચિંતન ખંડ", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 8, bold_all=True)
    add_rich_para(doc, "૩ સાધના પ્રયોગો :", 10.5, (139, 69, 19), WD_ALIGN_PARAGRAPH.LEFT, 2, 2, bold_all=True)
    for i, it in enumerate(s["sadhana_prayog"], 1):
        add_rich_para(doc, it, 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 2, left_indent=0.2)
    add_rich_para(doc, "૫ આત્મપ્રશ્નો :", 10.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 2, 4, bold_all=True)
    for i, it in enumerate(s["atmaprashna"], 1):
        add_rich_para(doc, f"{i}. {it}", 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 2, left_indent=0.2)
    add_rich_para(doc, "૫ સાધના સૂત્રો :", 10.5, (25, 25, 112), WD_ALIGN_PARAGRAPH.LEFT, 2, 4, bold_all=True)
    for i, it in enumerate(s["sadhana_sutra"], 1):
        add_rich_para(doc, f"{i}. {it}", 10.5, (25, 25, 112), WD_ALIGN_PARAGRAPH.JUSTIFY, 2, left_indent=0.2, bold_all=True)

    doc.add_page_break()

# 6. Parishishta 1 (Compact ~2 pages: 25 original shlokas + only Gujarati meanings)
add_rich_para(doc, "પરિશિષ્ટ ૧ : મૂળ પરમજ્યોતિ પંચવિંશતિકા (૨૫ શ્લોકો અને ગુજરાતી અર્થ)", 14, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 8, 0, bold_all=True)
for s in shlokas:
    first_meaning = s["bhavanuvada"].splitlines()[0].strip()
    add_rich_para(doc, f"({s['num']}) {s['shloka'].replace(chr(10), ' ')}", 9.5, (25, 25, 90), WD_ALIGN_PARAGRAPH.LEFT, 1, 2, bold_all=True, line_spacing=1.15)
    add_rich_para(doc, f"અર્થ : {first_meaning}", 9, (35, 35, 40), WD_ALIGN_PARAGRAPH.JUSTIFY, 4, 0, line_spacing=1.15)
doc.add_page_break()

# 7. Parishishta 2 (Compact ~2 pages: all 25 Gujarati Dohas)
add_rich_para(doc, "પરિશિષ્ટ ૨ : પરમજ્યોતિ પંચવિંશતિકા — સંપૂર્ણ ૨૫ ગેય દોહરા", 14, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 8, 0, bold_all=True)
for s in shlokas:
    doha_oneline = " / ".join([ln.strip() for ln in s["gurjar_kavya"].splitlines() if ln.strip()])
    add_rich_para(doc, f"દોહરો {s['num']} : {doha_oneline}", 9.5, (75, 0, 130), WD_ALIGN_PARAGRAPH.LEFT, 4, 1, line_spacing=1.15)

# 8. Prashasti (12 Shlokas)
if "prashasti" in fm:
    doc.add_page_break()
    add_rich_para(doc, fm["prashasti"]["title"], 15, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 10, 4, bold_all=True)
    for p_sh in fm["prashasti"]["shlokas"]:
        p_psh = add_rich_para(doc, p_sh["sa"], 11.5, (25, 25, 90), WD_ALIGN_PARAGRAPH.CENTER, 4, 2, bold_all=True)
        shade_para(p_psh, "FDF6E3")
        add_rich_para(doc, p_sh["gu"], 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 2)

docx_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Complete.docx")
doc.save(docx_path)
print("Saved DOCX:", docx_path)

# ================= BUILD HTML & PDF =================
def md_to_html(text):
    esc = html.escape(text)
    esc = re.sub(r"\*\*(.*?)\*\*", r"<strong>\1</strong>", esc, flags=re.DOTALL)
    esc = re.sub(r"\*([^\*]+?)\*", r"<em>\1</em>", esc)
    esc = esc.replace("\n", "<br>")
    return esc

def vritti_to_html(text):
    blocks = text.split("\n\n")
    out = []
    for b in blocks:
        b = b.strip()
        if not b:
            continue
        lines = b.splitlines()
        q_lines = [ln.lstrip("> ").strip() for ln in lines if ln.strip().startswith(">")]
        nq_lines = [ln.strip() for ln in lines if not ln.strip().startswith(">")]
        is_sam = ("समन्वय-सन्देश" in b or "સમન્વય-સંદેશ" in b)
        if is_sam:
            if nq_lines:
                out.append(f'<div style="text-align:center; font-weight:bold; color:#2E6B4E; font-size:12.4pt; margin:14px 0 6px 0;">{md_to_html(" ".join(nq_lines))}</div>')
            if q_lines:
                out.append(f'<div class="samanvaya-box">{md_to_html(chr(10).join(q_lines))}</div>')
        elif nq_lines and q_lines:
            out.append(f"<p>{md_to_html(' '.join(nq_lines))}</p>")
            out.append(f'<div class="quote-box">{md_to_html(chr(10).join(q_lines))}</div>')
        elif q_lines:
            out.append(f'<div class="quote-box">{md_to_html(chr(10).join(q_lines))}</div>')
        elif "समन्वय-सन्देश" in b or "સમન્વય-સંદેશ" in b:
            out.append(f'<div class="samanvaya-box">{md_to_html(b)}</div>')
        else:
            out.append(f"<p>{md_to_html(b)}</p>")
    return "\n".join(out)

css = """
@page {
    size: A4;
    margin: 18mm 18mm 20mm 18mm;
    @top-left { content: ""; }
    @top-center { content: ""; }
    @top-right { content: ""; }
    @bottom-left { content: ""; }
    @bottom-right { content: ""; }
    @bottom-center {
        content: "— " counter(page) " —";
        font-family: 'Nirmala UI', 'Noto Sans Devanagari', sans-serif;
        font-size: 9.5pt;
        color: #555555;
    }
}
@page :first {
    @bottom-center { content: none; }
}
body { font-family: 'Sanskrit Text', 'Shruti', 'Nirmala UI', 'Noto Sans Devanagari', 'Noto Sans Gujarati', sans-serif; color: #1e1e24; line-height: 1.6; font-size: 11pt; }
.page-break { page-break-after: always; }
.title-page { text-align: center; padding-top: 90px; }
.invoc { color: #8B4513; font-size: 15pt; font-weight: bold; margin-bottom: 24px; }
.main-title-sa { color: #800020; font-size: 28pt; font-weight: bold; margin: 10px 0; }
.main-title-gu { color: #800020; font-size: 22pt; font-weight: bold; margin: 0 0 22px 0; }
.subj-title { color: #19416E; font-size: 13pt; font-weight: bold; margin: 12px 0; }
.author { color: #282850; font-size: 13pt; font-weight: bold; margin: 16px 0; }
.subtitle { color: #444; font-size: 11.5pt; margin: 16px auto; max-width: 85%; }
h1 { color: #800020; font-size: 16pt; border-bottom: 2px solid #B8860B; padding-bottom: 6px; margin-bottom: 14px; }
h2.shloka-title { color: #800020; font-size: 13.5pt; text-align: center; margin: 4px 0 12px 0; }
.shloka-num { color: #8B4513; font-size: 11.5pt; font-weight: bold; text-align: center; }
h3.sec-sa { color: #800020; font-size: 11.5pt; margin: 10px 0 4px 0; }
h3.sec-gu { color: #005A5A; font-size: 11.5pt; margin: 10px 0 4px 0; }
p { text-align: justify; margin: 6px 0; }
.shloka-box { background: #FDF6E3; border: 1px solid #E6D5A9; border-radius: 6px; padding: 10px 14px; text-align: center; color: #19195A; font-size: 12pt; font-weight: bold; margin: 6px 0 10px 0; }
.kavya-box { background: #F9F6FF; border: 1px solid #DFD5F5; border-radius: 6px; padding: 8px 14px; text-align: center; color: #4B0082; font-size: 11pt; margin: 6px 0 10px 0; }
.bhav-box { border-left: 4px solid #005A5A; padding: 6px 12px; background: #F4FAFA; margin: 6px 0 10px 0; text-align: justify; }
.quote-box { background: #F8F5EE; border-left: 4px solid #8B4513; padding: 8px 14px; margin: 8px 0 10px 18px; color: #191955; font-size: 10.5pt; }
.samanvaya-box { background: #F0F7F4; border-left: 4px solid #2E6B4E; padding: 8px 14px; margin: 10px 0; color: #1E3A2F; font-size: 10.5pt; }
.sadhana-box { background: #FAFAFC; border: 1px solid #DDDDE6; border-radius: 6px; padding: 10px 14px; margin-top: 12px; }
.sadhana-box h3 { margin: 0 0 6px 0; font-size: 12.6pt; font-weight: bold; color: #800020; }
.sadhana-box h4 { margin: 8px 0 4px 0; font-size: 11.6pt; font-weight: bold; color: #8B4513; }
.sadhana-box ol { margin: 2px 0 6px 0; padding-left: 20px; font-size: 10.5pt; }
.toc-list { list-style: none; padding-left: 0; font-size: 10pt; line-height: 1.45; }
.toc-sub { padding-left: 18px; color: #333; }
.app-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 8px 14px; }
.app-card { border: 1px solid #E2D9C5; background: #FFFDF8; border-radius: 5px; padding: 6px 8px; font-size: 8.5pt; line-height: 1.35; break-inside: avoid; }
.app-shl { color: #19195A; font-weight: bold; margin-bottom: 3px; }
.app-m { color: #333; text-align: justify; }
.app-doha { border: 1px solid #DFD5F5; background: #FAF8FF; border-radius: 5px; padding: 6px 8px; font-size: 8.8pt; line-height: 1.38; color: #4B0082; break-inside: avoid; }
"""

html_parts = [f'<!DOCTYPE html><html lang="gu"><head><meta charset="utf-8"><title>{fm["title_page"]["sanskrit_title"]}</title><style>{css}</style></head><body>']

# 1. Title Page
html_parts.append(f'<div class="page-break title-page"><div class="invoc">{md_to_html(fm["title_page"]["invocation"])}</div><div class="author" style="margin-top:60px;">{md_to_html(fm["title_page"]["author"])}</div>' + (f'<div class="subtitle" style="margin-top:6px;">{md_to_html(fm["title_page"]["author_note"])}</div>' if fm["title_page"].get("author_note") else '') + f'<div class="main-title-sa">{md_to_html(fm["title_page"]["sanskrit_title"])}</div>' + (f'<div class="subtitle">{md_to_html(fm["title_page"]["subtitle"])}</div>' if fm["title_page"].get("subtitle") else '') + '</div>')

# 2. Prastavana
html_parts.append(f'<div class="page-break"><h1>{md_to_html(fm["prastavana"]["title"])}</h1>')
for p in fm["prastavana"]["paragraphs"]:
    html_parts.append(f"<p>{md_to_html(p)}</p>")
html_parts.append('</div>')

# 3. Granth Pravesh
html_parts.append(f'<div class="page-break"><h1>{md_to_html(fm["granth_pravesh"]["title"])}</h1>')
for p in fm["granth_pravesh"]["paragraphs"]:
    html_parts.append(f"<p>{md_to_html(p)}</p>")
html_parts.append('</div>')

# 4. TOC
html_parts.append('<div class="page-break"><h1 style="text-align:center;">विषयानुक्रमणिका (વિષયાનુક્રમણિકા)</h1><ul class="toc-list">')
for t in toc_top:
    html_parts.append(f"<li><strong>{md_to_html(t)}</strong></li>")
for s in shlokas:
    html_parts.append(f'<li class="toc-sub">શ્લોક {s["num"]} : {md_to_html(s["title"])}</li>')
html_parts.append('<li style="margin-top:6px;"><strong>પરિશિષ્ટ ૧ : મૂળ પરમજ્યોતિ પંચવિંશતિકા (૨૫ શ્લોકો અને ગુજરાતી અર્થ)</strong></li>')
html_parts.append('<li><strong>પરિશિષ્ટ ૨ : પરમજ્યોતિ પંચવિંશતિકા — સંપૂર્ણ ૨૫ ગુર્જર કાવ્ય</strong></li>')
if "prashasti" in fm:
    html_parts.append('<li><strong>॥ प्रशस्तिः ॥ (૧૨ પ્રશસ્તિ શ્લોકો)</strong></li>')
html_parts.append('</ul></div>')

# 4B. Mangalacharana (1 Shloka + Granth Pravesh on 1 page)
if "mangalacharana" in fm:
    html_parts.append(f'<div class="page-break"><h1 style="text-align:center;">{md_to_html(fm["mangalacharana"]["title"])}</h1>')
    for m_sh in fm["mangalacharana"]["shlokas"]:
        html_parts.append(f'<p style="text-align:center; color:#19195A; font-size:10.5pt; margin:6px 0 8px 0;">{md_to_html(m_sh["sa"])}</p>')
        html_parts.append(f'<p style="margin-bottom:10px;">{md_to_html(m_sh["gu"])}</p>')
    if "granth_pravesh_sa" in fm["mangalacharana"]:
        html_parts.append(f'<h3 class="sec-sa">ग्रन्थ-प्रवेशः</h3><p>{md_to_html(fm["mangalacharana"]["granth_pravesh_sa"])}</p>')
    if "granth_pravesh_gu" in fm["mangalacharana"]:
        html_parts.append(f'<h3 class="sec-gu">ગ્રંથ-પ્રવેશ અનુવાદ</h3><p>{md_to_html(fm["mangalacharana"]["granth_pravesh_gu"])}</p>')
    html_parts.append('</div>')

# 5. Shlokas 1-25
for s in shlokas:
    html_parts.append('<div class="page-break">')
    html_parts.append(f'<div class="shloka-num">શ્લોક {s["num"]}</div>')
    html_parts.append(f'<h2 class="shloka-title">{md_to_html(s["title"])}</h2>')
    html_parts.append(f'<h3 class="sec-sa">अवतरणिका</h3><p>{md_to_html(s["avataranika_sa"])}</p>')
    html_parts.append(f'<h3 class="sec-gu">અવતરણિકાનો અનુવાદ</h3><p>{md_to_html(s["avataranika_gu"])}</p>')
    html_parts.append(f'<h3 class="sec-sa" style="text-align:center;">मूल श्लोकः</h3><div class="shloka-box">{md_to_html(s["shloka"])}</div>')
    html_parts.append(f'<h3 class="sec-sa" style="text-align:center; color:#8B4513;">ગુર્જર કાવ્ય</h3><div class="kavya-box">{md_to_html(s["gurjar_kavya"])}</div>')
    html_parts.append(f'<h3 class="sec-gu">ભાવાનુવાદ</h3><div class="bhav-box">{md_to_html(s["bhavanuvada"])}</div>')
    html_parts.append(f'<h3 class="sec-sa">परमरसवृत्तिः</h3>{vritti_to_html(s["vritti_sa"])}')
    html_parts.append(f'<h3 class="sec-gu">પરમરસવૃત્તિનો અનુવાદ</h3>{vritti_to_html(s["vritti_gu"])}')
    html_parts.append('<div class="sadhana-box"><h3 class="sec-sa" style="margin-top:0;">વ્યાવહારિક સાધના અને આત્મ-ચિંતન ખંડ</h3>')
    html_parts.append('<h4>૩ સાધના પ્રયોગો :</h4><ul style="list-style:none; padding-left:14px; margin:2px 0 6px 0; font-size:10.5pt;">' + "".join([f"<li style='margin:3px 0;'>{md_to_html(x)}</li>" for x in s["sadhana_prayog"]]) + '</ul>')
    html_parts.append('<h4>૫ આત્મપ્રશ્નો :</h4><ol>' + "".join([f"<li>{md_to_html(x)}</li>" for x in s["atmaprashna"]]) + '</ol>')
    html_parts.append('<h4>૫ સાધના સૂત્રો :</h4><ol>' + "".join([f"<li><strong>{md_to_html(x)}</strong></li>" for x in s["sadhana_sutra"]]) + '</ol>')
    html_parts.append('</div></div>')

# 6. Parishishta 1 (Compact 2-column ~2 pages)
html_parts.append('<div class="page-break"><h1 style="text-align:center;">પરિશિષ્ટ ૧ : મૂળ પરમજ્યોતિ પંચવિંશતિકા (૨૫ શ્લોકો અને ગુજરાતી અર્થ)</h1><div class="app-grid">')
for s in shlokas:
    first_meaning = s["bhavanuvada"].splitlines()[0].strip()
    html_parts.append(f'<div class="app-card"><div class="app-shl">({s["num"]}) {md_to_html(s["shloka"])}</div><div class="app-m"><strong>અર્થ :</strong> {md_to_html(first_meaning)}</div></div>')
html_parts.append('</div></div>')

# 7. Parishishta 2 (Compact 2-column ~2 pages)
html_parts.append('<div class="page-break"><h1 style="text-align:center;">પરિશિષ્ટ ૨ : પરમજ્યોતિ પંચવિંશતિકા — સંપૂર્ણ ૨૫ ગેય દોહરા</h1><div class="app-grid">')
for s in shlokas:
    html_parts.append(f'<div class="app-doha"><strong>દોહરો {s["num"]} :</strong><br>{md_to_html(s["gurjar_kavya"])}</div>')
html_parts.append('</div></div>')

# 8. Prashasti (12 Shlokas)
if "prashasti" in fm:
    html_parts.append(f'<div><h1 style="text-align:center;">{md_to_html(fm["prashasti"]["title"])}</h1>')
    for p_sh in fm["prashasti"]["shlokas"]:
        html_parts.append(f'<div class="shloka-box">{md_to_html(p_sh["sa"])}</div>')
        html_parts.append(f'<p style="margin-bottom:10px;">{md_to_html(p_sh["gu"])}</p>')
    html_parts.append('</div>')

html_parts.append('</body></html>')

html_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Complete.html")
with open(html_path, "w", encoding="utf-8") as f:
    f.write("\n".join(html_parts))
print("Saved HTML:", html_path)

pdf_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Complete.pdf")
chrome_exe = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
subprocess.run([chrome_exe, "--headless", "--disable-gpu", f"--print-to-pdf={pdf_path}", html_path], check=True)
print("Saved PDF:", pdf_path)
