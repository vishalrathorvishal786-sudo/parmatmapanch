import json, re, glob, subprocess, html as html_mod
import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

d1 = json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_1_13.json', encoding='utf-8'))
d2 = json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_14_25.json', encoding='utf-8'))
all_data = d1 + d2
json.dump(all_data, open('D:/parmatmapanchvinshika/parmatmapanch/src/sakshi_patha_25.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

excluded = set(json.load(open('D:/parmatmapanchvinshika/parmatmapanch/src/paramjyoti_excluded.json', encoding='utf-8')))

# Load vritti_sa for all 25 shlokas to verify every anchor verbatim
vritti_map = {}
for f in sorted(glob.glob('D:/parmatmapanchvinshika/parmatmapanch/src/shlokas_*.json')):
    for s in json.load(open(f, encoding='utf-8')):
        vritti_map[s['num']] = s['vritti_sa']

seen_pathas = {}
errors = []
for item in all_data:
    num = item['num']
    v_sa = vritti_map[num]
    mula = item['mula_pathas']
    tika = item['tika_pathas']
    if len(mula) != 2 or len(tika) != 2:
        errors.append(f"Shloka {num}: expected 2+2 pathas, got {len(mula)}+{len(tika)}")
    for kind, lst in [('mula', mula), ('tika', tika)]:
        for idx, entry in enumerate(lst, 1):
            for k in ('anchor', 'avataranika', 'patha', 'source', 'upasamhara'):
                if not entry.get(k, '').strip():
                    errors.append(f"Shloka {num} {kind}[{idx}] missing {k}")
            if entry['anchor'] not in v_sa:
                errors.append(f"Shloka {num} {kind}[{idx}] anchor NOT FOUND in vritti_sa: {entry['anchor'][:60]}")
            c = re.sub(r'[\s।॥\d०-९]+', '', entry['patha'])
            for ex in excluded:
                if ex in c or c[:20] in ex:
                    errors.append(f"Shloka {num} {kind}[{idx}] overlaps excluded verse")
            if c in seen_pathas:
                errors.append(f"Shloka {num} {kind}[{idx}] duplicates Shloka {seen_pathas[c]}")
            seen_pathas[c] = f"{num} {kind}[{idx}]"
            for field_val in entry.values():
                if 'परमज्योति' in field_val or 'परम ज्योति' in field_val or 'Paramjyoti' in field_val:
                    errors.append(f"Shloka {num} {kind}[{idx}] mentions excluded name!")

if errors:
    print("AUDIT ERRORS:")
    for e in errors:
        print(" -", e)
    raise SystemExit(1)

print(f"AUDIT PASSED 100%! {len(all_data)} shlokas, {len(seen_pathas)} unique Sakshi Pathas, 100/100 anchors verified verbatim in vritti_sa.")

def clean_md(s):
    return s.replace('**', '')

# 1. Generate Markdown
md_lines = [
    "# ॥ श्री परमात्मपञ्चविंशतिका — साक्षी-पाठ-संग्रहः निवेश-रिपोर्ट-सहितः ॥",
    "**रचयिता:** महोपाध्याय श्रीमद्यशोविजयगणि  ",
    "**प्रामाणिक-आधारः:** नमो दंसणस्स (भाग १-२), आचाराङ्गसूत्रम्, उत्तराध्ययनसूत्रम् एवं प्राचीनजैनागमाः  ",
    "**स्वरूपम्:** प्रत्येकं श्लोकाय ४ साक्षीपाठाः (२ मूलश्लोकपदार्थपुष्टये + २ टीकापदार्थपुष्टये), संस्कृत-अवतरणिका, एकपङ्क्ति-संस्कृत-उपसंहारः, तथा मूलटीकायां सटीक-निवेशस्थान-निर्देशः च।\n",
    "---\n"
]

report_rows = []
for item in all_data:
    num = item['num']
    md_lines.append(f"## श्लोक {num}")
    md_lines.append(f"> **{item['shloka'].replace(chr(10), '  ' + chr(10) + '> ')}**\n")
    for sec_title, key, base, label_short in [
        ("(क) मूलश्लोकपदार्थपुष्टये साक्षीपाठाः", 'mula_pathas', 0, "मूलपदार्थः"),
        ("(ख) टीकापदार्थगुम्फनपुष्टये साक्षीपाठाः", 'tika_pathas', 2, "टीकापदार्थः")
    ]:
        md_lines.append(f"### {sec_title}")
        for i, e in enumerate(item[key], 1):
            idx_num = base + i
            anc = clean_md(e['anchor'])
            md_lines.append(f"**{idx_num}. निवेश-स्थानम् (मूलटीकायां निवेशः):** *“{anc}”* इत्यस्य अनन्तरं निवेशनीयम्।  ")
            md_lines.append(f"**अवतरणिका:** {e['avataranika']}")
            p_md = e['patha'].replace('\n', '  \n> ')
            md_lines.append(f"> **{p_md}**  \n> — *({e['source']})*")
            md_lines.append(f"**उपसंहारः:** {e['upasamhara']}\n")
            report_rows.append((num, idx_num, label_short, e['source'], anc))
    md_lines.append("---\n")

md_lines.append("## समग्र-निवेश-स्थान-रिपोर्ट (Insertion Report Table)\n")
md_lines.append("| श्लोकः | क्रमः | वर्गः | प्रामाणिकः सन्दर्भः | मूलसंस्कृतवृत्तौ निवेश-स्थानम् (यस्य पदस्य अनन्तरं योजनीयम्) |")
md_lines.append("|---:|---:|---|---|---|")
for num, idx_num, lbl, src, anc in report_rows:
    md_lines.append(f"| {num} | {idx_num} | {lbl} | {src} | …{anc}… |")

md_path = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Sakshi_Patha.md'
open(md_path, 'w', encoding='utf-8').write('\n'.join(md_lines))
print("Saved MD:", md_path)

# 2. Generate DOCX
doc = docx.Document()
for sec in doc.sections:
    sec.top_margin = Inches(0.75)
    sec.bottom_margin = Inches(0.75)
    sec.left_margin = Inches(0.8)
    sec.right_margin = Inches(0.8)

def add_shaded_para(doc_obj, text, bold=False, italic=False, size=10.5, color_rgb=(30, 30, 30), fill_hex=None, border_hex=None, space_before=3, space_after=5):
    p = doc_obj.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25
    if fill_hex or border_hex:
        pPr = p._p.get_or_add_pPr()
        if fill_hex:
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), fill_hex)
            pPr.append(shd)
        if border_hex:
            pBdr = OxmlElement('w:pBdr')
            left = OxmlElement('w:left')
            left.set(qn('w:val'), 'single')
            left.set(qn('w:sz'), '18')
            left.set(qn('w:space'), '8')
            left.set(qn('w:color'), border_hex)
            pBdr.append(left)
            pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = 'Nirmala UI'
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.font.color.rgb = RGBColor(*color_rgb)
    return p

h = doc.add_paragraph()
h.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = h.add_run("॥ श्री परमात्मपञ्चविंशतिका — साक्षी-पाठ-संग्रहः निवेश-रिपोर्ट-सहितः ॥")
r.font.name = 'Nirmala UI'; r.font.size = Pt(18); r.bold = True; r.font.color.rgb = RGBColor(128, 32, 0)

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
sr = sub.add_run("रचयिता: महोपाध्याय श्रीमद्यशोविजयगणि | आधार: नमो दंसणस्स (भाग १-२), आचाराङ्ग एवं उत्तराध्ययन सूत्र\nसंस्कृत-अवतरणिका, एकपङ्क्ति-संस्कृत-उपसंहार एवं मूलटीका-निवेशस्थान-निर्देश सहित")
sr.font.name = 'Nirmala UI'; sr.font.size = Pt(10); sr.font.color.rgb = RGBColor(85, 85, 85)

for item in all_data:
    add_shaded_para(doc, f"श्लोक {item['num']}", bold=True, size=13.5, color_rgb=(128, 32, 0), space_before=12, space_after=3)
    add_shaded_para(doc, item['shloka'], bold=True, size=11, color_rgb=(90, 20, 0), fill_hex='FDF3E7', border_hex='C87D28', space_before=2, space_after=6)

    for section_title, key, base_idx in [
        ("(क) मूलश्लोकपदार्थपुष्टये साक्षीपाठाः", 'mula_pathas', 0),
        ("(ख) टीकापदार्थगुम्फनपुष्टये साक्षीपाठाः", 'tika_pathas', 2)
    ]:
        add_shaded_para(doc, section_title, bold=True, size=11, color_rgb=(25, 65, 110), space_before=7, space_after=3)
        for i, e in enumerate(item[key], 1):
            anc = clean_md(e['anchor'])
            add_shaded_para(doc, f"{base_idx+i}. निवेश-स्थानम् (मूलटीकायाम्): “{anc}” इत्यस्य अनन्तरं निवेशनीयम्।", bold=True, size=9.5, color_rgb=(90, 60, 0), fill_hex='FFF9E6', border_hex='D4A017', space_before=2, space_after=2)

            p1 = doc.add_paragraph()
            p1.paragraph_format.space_before = Pt(2); p1.paragraph_format.space_after = Pt(2)
            r1 = p1.add_run("अवतरणिका: "); r1.font.name = 'Nirmala UI'; r1.font.size = Pt(10.5); r1.bold = True
            r2 = p1.add_run(e['avataranika']); r2.font.name = 'Nirmala UI'; r2.font.size = Pt(10.5)

            add_shaded_para(doc, f"{e['patha']}\n— ({e['source']})", bold=True, size=10.5, color_rgb=(70, 25, 10), fill_hex='F4F6F9', border_hex='3B6998', space_before=2, space_after=2)

            p3 = doc.add_paragraph()
            p3.paragraph_format.space_before = Pt(2); p3.paragraph_format.space_after = Pt(5)
            u1 = p3.add_run("उपसंहारः: "); u1.font.name = 'Nirmala UI'; u1.font.size = Pt(10.5); u1.bold = True; u1.font.color.rgb = RGBColor(0, 95, 60)
            u2 = p3.add_run(e['upasamhara']); u2.font.name = 'Nirmala UI'; u2.font.size = Pt(10.5)

doc.add_page_break()
add_shaded_para(doc, "समग्र-निवेश-स्थान-रिपोर्ट (Insertion Report Table)", bold=True, size=14, color_rgb=(128, 32, 0), space_before=4, space_after=6)
tbl = doc.add_table(rows=1, cols=5)
tbl.style = 'Table Grid'
hdrs = ["श्लोकः", "क्रमः", "वर्गः", "सन्दर्भः", "मूलसंस्कृतवृत्तौ निवेश-स्थानम् (यस्य पदस्य अनन्तरम्)"]
for j, ht in enumerate(hdrs):
    cell = tbl.rows[0].cells[j]
    cell.text = ht
    for r in cell.paragraphs[0].runs:
        r.font.name = 'Nirmala UI'; r.font.size = Pt(9); r.bold = True
for num, idx_num, lbl, src, anc in report_rows:
    row = tbl.add_row().cells
    for j, val in enumerate([str(num), str(idx_num), lbl, src, f"…{anc}…"]):
        row[j].text = val
        for r in row[j].paragraphs[0].runs:
            r.font.name = 'Nirmala UI'; r.font.size = Pt(8.5)

docx_path = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Sakshi_Patha.docx'
doc.save(docx_path)
print("Saved DOCX:", docx_path)

# 3. Generate HTML & PDF
blocks = []
for item in all_data:
    shloka_html = html_mod.escape(item['shloka']).replace('\n', '<br/>')
    sec_html = []
    for title, key, base in [
        ("(क) मूलश्लोकपदार्थपुष्टये साक्षीपाठाः", 'mula_pathas', 0),
        ("(ख) टीकापदार्थगुम्फनपुष्टये साक्षीपाठाः", 'tika_pathas', 2)
    ]:
        items_html = []
        for i, e in enumerate(item[key], 1):
            anc = html_mod.escape(clean_md(e['anchor']))
            p_html = html_mod.escape(e['patha']).replace('\n', '<br/>')
            items_html.append(f"""
            <div class="sakshi-item">
              <div class="anchor-box"><span class="albl">{base+i}. निवेश-स्थानम्:</span> “{anc}” इत्यस्य अनन्तरं निवेशनीयम्।</div>
              <div class="av"><span class="lbl">अवतरणिका:</span> {html_mod.escape(e['avataranika'])}</div>
              <div class="quote">{p_html}<div class="src">— ({html_mod.escape(e['source'])})</div></div>
              <div class="up"><span class="ulbl">उपसंहारः:</span> {html_mod.escape(e['upasamhara'])}</div>
            </div>""")
        sec_html.append(f'<div class="subsec"><h3>{html_mod.escape(title)}</h3>{"".join(items_html)}</div>')
    blocks.append(f"""
    <section class="shloka-block">
      <h2>श्लोक {item['num']}</h2>
      <div class="mula">{shloka_html}</div>
      {"".join(sec_html)}
    </section>""")

trows = "".join(
    f"<tr><td class='c'>{num}</td><td class='c'>{idx_num}</td><td>{html_mod.escape(lbl)}</td><td>{html_mod.escape(src)}</td><td>…{html_mod.escape(anc)}…</td></tr>"
    for num, idx_num, lbl, src, anc in report_rows
)

full_html = f"""<!DOCTYPE html>
<html lang="sa">
<head>
<meta charset="utf-8"/>
<title>परमात्मपञ्चविंशतिका — साक्षी-पाठ-संग्रहः निवेश-रिपोर्ट-सहितः</title>
<style>
  @page {{ size: A4; margin: 16mm 14mm; }}
  body {{ font-family: "Nirmala UI", "Noto Sans Devanagari", sans-serif; color: #222; line-height: 1.5; font-size: 10.5pt; }}
  header {{ text-align: center; border-bottom: 2px solid #8b2500; padding-bottom: 10px; margin-bottom: 16px; }}
  header h1 {{ color: #8b2500; margin: 0 0 6px 0; font-size: 18pt; }}
  header p {{ color: #555; margin: 2px 0; font-size: 9.5pt; }}
  .shloka-block {{ margin-bottom: 18px; }}
  .shloka-block h2 {{ color: #8b2500; border-left: 4px solid #8b2500; padding-left: 8px; margin: 12px 0 6px 0; font-size: 13.5pt; page-break-after: avoid; }}
  .mula {{ background: #fdf3e7; border-left: 4px solid #c87d28; padding: 7px 11px; font-weight: bold; color: #5a1400; margin-bottom: 8px; page-break-inside: avoid; }}
  .subsec h3 {{ color: #19416e; font-size: 11pt; margin: 9px 0 5px 0; page-break-after: avoid; }}
  .sakshi-item {{ margin-bottom: 9px; page-break-inside: avoid; }}
  .anchor-box {{ background: #fff9e6; border-left: 3px solid #d4a017; padding: 4px 9px; font-size: 9.5pt; color: #5a3c00; margin-bottom: 3px; }}
  .albl {{ font-weight: bold; }}
  .lbl {{ font-weight: bold; color: #222; }}
  .quote {{ background: #f4f6f9; border-left: 4px solid #3b6998; padding: 6px 11px; margin: 4px 0; font-weight: bold; color: #3a1808; }}
  .src {{ font-weight: normal; font-style: italic; color: #555; font-size: 9pt; margin-top: 2px; }}
  .ulbl {{ font-weight: bold; color: #005f3c; }}
  .up {{ margin-top: 2px; }}
  .report-sec {{ page-break-before: always; }}
  .report-sec h2 {{ color: #8b2500; border-bottom: 2px solid #8b2500; padding-bottom: 4px; font-size: 14pt; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 8.5pt; margin-top: 8px; }}
  th, td {{ border: 1px solid #bbb; padding: 4px 6px; text-align: left; vertical-align: top; }}
  th {{ background: #fdf3e7; color: #5a1400; }}
  td.c {{ text-align: center; font-weight: bold; }}
</style>
</head>
<body>
<header>
  <h1>॥ श्री परमात्मपञ्चविंशतिका — साक्षी-पाठ-संग्रहः निवेश-रिपोर्ट-सहितः ॥</h1>
  <p>रचयिता: महोपाध्याय श्रीमद्यशोविजयगणि | आधारः: नमो दंसणस्स (भाग १-२), आचाराङ्ग एवं उत्तराध्ययन सूत्र</p>
  <p>संस्कृत-अवतरणिका, एकपङ्क्ति-संस्कृत-उपसंहारः तथा मूलसंस्कृतवृत्तौ सटीक-निवेशस्थान-निर्देशः च</p>
</header>
{"".join(blocks)}
<section class="report-sec">
  <h2>समग्र-निवेश-स्थान-रिपोर्ट (Insertion Report — १०० साक्षीपाठाः)</h2>
  <table>
    <thead><tr><th>श्लोकः</th><th>क्रमः</th><th>वर्गः</th><th>प्रामाणिकः सन्दर्भः</th><th>मूलसंस्कृतवृत्तौ निवेश-स्थानम् (यस्य पदस्य अनन्तरम्)</th></tr></thead>
    <tbody>{trows}</tbody>
  </table>
</section>
</body>
</html>"""

html_path = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Sakshi_Patha.html'
pdf_path = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Sakshi_Patha.pdf'
open(html_path, 'w', encoding='utf-8').write(full_html)
print("Saved HTML:", html_path)

chrome = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
subprocess.run([chrome, "--headless", "--disable-gpu", f"--print-to-pdf={pdf_path}", html_path], check=True)
print("Saved PDF:", pdf_path)
