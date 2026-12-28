import os, subprocess
import compile_book as cb
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE = cb.BASE
fm = cb.fm
shlokas_01_05 = [s for s in cb.shlokas if 1 <= s["num"] <= 5]
assert len(shlokas_01_05) == 5, f"Expected 5 shlokas, got {len(shlokas_01_05)}"

# ================= BUILD DOCX (Mangalacharana + Shlokas 1-5) =================
doc = Document()
for sec in doc.sections:
    sec.top_margin = Inches(0.8)
    sec.bottom_margin = Inches(0.8)
    sec.left_margin = Inches(0.85)
    sec.right_margin = Inches(0.85)

# 1. Title Page
cb.add_rich_para(doc, fm["title_page"]["invocation"], 14, (139, 69, 19), WD_ALIGN_PARAGRAPH.CENTER, 24, 60, bold_all=True)
cb.add_rich_para(doc, fm["title_page"]["author"], 13, (40, 40, 80), WD_ALIGN_PARAGRAPH.CENTER, 20, 40, bold_all=True)
cb.add_rich_para(doc, fm["title_page"]["sanskrit_title"], 28, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 16, 10, bold_all=True)
cb.add_rich_para(doc, fm["title_page"]["subtitle"], 11.5, (60, 60, 60), WD_ALIGN_PARAGRAPH.CENTER, 12, 20)
doc.add_page_break()

# Mangalacharana
if "mangalacharana" in fm:
    cb.add_rich_para(doc, fm["mangalacharana"]["title"], 15, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 10, 4, bold_all=True)
    for m_sh in fm["mangalacharana"]["shlokas"]:
        p_msh = cb.add_rich_para(doc, m_sh["sa"], 11.5, (25, 25, 90), WD_ALIGN_PARAGRAPH.CENTER, 4, 2, bold_all=True)
        cb.shade_para(p_msh, "FDF6E3")
        cb.add_rich_para(doc, m_sh["gu"], 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 2)
    doc.add_page_break()

# Shlokas 1-5
for idx, s in enumerate(shlokas_01_05):
    cb.add_rich_para(doc, f"શ્લોક {s['num']}", 11, (139, 69, 19), WD_ALIGN_PARAGRAPH.CENTER, 2, 0, bold_all=True)
    cb.add_rich_para(doc, s["title"], 14, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 10, 0, bold_all=True)

    cb.add_rich_para(doc, "अवतरणिका", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 3, 4, bold_all=True)
    cb.add_rich_para(doc, s["avataranika_sa"], 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 6)

    cb.add_rich_para(doc, "અવતરણિકાનો અનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 3, 2, bold_all=True)
    cb.add_rich_para(doc, s["avataranika_gu"], 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8)

    cb.add_rich_para(doc, "मूल श्लोकः", 11, (128, 0, 32), WD_ALIGN_PARAGRAPH.CENTER, 3, 4, bold_all=True)
    p_shl = cb.add_rich_para(doc, s["shloka"], 12.5, (25, 25, 90), WD_ALIGN_PARAGRAPH.CENTER, 8, 2, bold_all=True)
    cb.shade_para(p_shl, "FDF6E3")

    cb.add_rich_para(doc, "ગુર્જર કાવ્ય", 11, (139, 69, 19), WD_ALIGN_PARAGRAPH.CENTER, 3, 4, bold_all=True)
    p_kav = cb.add_rich_para(doc, s["gurjar_kavya"], 11.5, (75, 0, 130), WD_ALIGN_PARAGRAPH.CENTER, 8, 2)
    cb.shade_para(p_kav, "F9F6FF")

    cb.add_rich_para(doc, "યશોરશ્મિ ભાવાનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 3, 4, bold_all=True)
    p_bhav = cb.add_rich_para(doc, s["bhavanuvada"], 11, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 2, left_indent=0.15)
    cb.set_borders(p_bhav, "005A5A", "8")

    cb.add_rich_para(doc, "परमरसवृत्तिः", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 6, bold_all=True)
    cb.render_vritti_docx(doc, s["vritti_sa"])

    cb.add_rich_para(doc, "પરમરસવૃત્તિનો અનુવાદ", 11.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 4, 6, bold_all=True)
    cb.render_vritti_docx(doc, s["vritti_gu"])

    cb.add_rich_para(doc, "વ્યાવહારિક સાધના અને આત્મ-ચિંતન ખંડ", 11.5, (128, 0, 32), WD_ALIGN_PARAGRAPH.LEFT, 4, 8, bold_all=True)
    cb.add_rich_para(doc, "૩ સાધના પ્રયોગો :", 10.5, (139, 69, 19), WD_ALIGN_PARAGRAPH.LEFT, 2, 2, bold_all=True)
    for it in s["sadhana_prayog"]:
        cb.add_rich_para(doc, it, 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 2, left_indent=0.2)
    cb.add_rich_para(doc, "૫ આત્મપ્રશ્નો :", 10.5, (0, 90, 90), WD_ALIGN_PARAGRAPH.LEFT, 2, 4, bold_all=True)
    for i, it in enumerate(s["atmaprashna"], 1):
        cb.add_rich_para(doc, f"{i}. {it}", 10.5, (30, 30, 35), WD_ALIGN_PARAGRAPH.JUSTIFY, 2, left_indent=0.2)
    cb.add_rich_para(doc, "૫ સાધના સૂત્રો :", 10.5, (25, 25, 112), WD_ALIGN_PARAGRAPH.LEFT, 2, 4, bold_all=True)
    for i, it in enumerate(s["sadhana_sutra"], 1):
        cb.add_rich_para(doc, f"{i}. {it}", 10.5, (25, 25, 112), WD_ALIGN_PARAGRAPH.JUSTIFY, 2, left_indent=0.2, bold_all=True)

    if idx < len(shlokas_01_05) - 1:
        doc.add_page_break()

docx_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Shlokas_01_05.docx")
doc.save(docx_path)
print("Saved DOCX (01-05):", docx_path)

# ================= BUILD HTML & PDF (Title Page + Mangalacharana + Shlokas 1-5) =================
html_parts = [f'<!DOCTYPE html><html lang="gu"><head><meta charset="utf-8"><title>{fm["title_page"]["sanskrit_title"]}</title><style>{cb.css}</style></head><body>']

# 1. Title Page
html_parts.append(f'<div class="page-break title-page"><div class="invoc">{cb.md_to_html(fm["title_page"]["invocation"])}</div><div class="author" style="margin-top:60px;">{cb.md_to_html(fm["title_page"]["author"])}</div><div class="main-title-sa">{cb.md_to_html(fm["title_page"]["sanskrit_title"])}</div><div class="subtitle">{cb.md_to_html(fm["title_page"]["subtitle"])}</div></div>')

if "mangalacharana" in fm:
    html_parts.append(f'<div class="page-break"><h1 style="text-align:center;">{cb.md_to_html(fm["mangalacharana"]["title"])}</h1>')
    for m_sh in fm["mangalacharana"]["shlokas"]:
        html_parts.append(f'<div class="shloka-box">{cb.md_to_html(m_sh["sa"])}</div>')
        html_parts.append(f'<p style="margin-bottom:10px;">{cb.md_to_html(m_sh["gu"])}</p>')
    html_parts.append('</div>')

for idx, s in enumerate(shlokas_01_05):
    cls = ' class="page-break"' if idx < len(shlokas_01_05) - 1 else ''
    html_parts.append(f'<div{cls}>')
    html_parts.append(f'<div class="shloka-num">શ્લોક {s["num"]}</div>')
    html_parts.append(f'<h2 class="shloka-title">{cb.md_to_html(s["title"])}</h2>')
    html_parts.append(f'<h3 class="sec-sa">अवतरणिका</h3><p>{cb.md_to_html(s["avataranika_sa"])}</p>')
    html_parts.append(f'<h3 class="sec-gu">અવતરણિકાનો અનુવાદ</h3><p>{cb.md_to_html(s["avataranika_gu"])}</p>')
    html_parts.append(f'<h3 class="sec-sa" style="text-align:center;">मूल श्लोकः</h3><div class="shloka-box">{cb.md_to_html(s["shloka"])}</div>')
    html_parts.append(f'<h3 class="sec-sa" style="text-align:center; color:#8B4513;">ગુર્જર કાવ્ય</h3><div class="kavya-box">{cb.md_to_html(s["gurjar_kavya"])}</div>')
    html_parts.append(f'<h3 class="sec-gu">યશોરશ્મિ ભાવાનુવાદ</h3><div class="bhav-box">{cb.md_to_html(s["bhavanuvada"])}</div>')
    html_parts.append(f'<h3 class="sec-sa">परमरसवृत्तिः</h3>{cb.vritti_to_html(s["vritti_sa"])}')
    html_parts.append(f'<h3 class="sec-gu">પરમરસવૃત્તિનો અનુવાદ</h3>{cb.vritti_to_html(s["vritti_gu"])}')
    html_parts.append('<div class="sadhana-box"><h3 class="sec-sa" style="margin-top:0;">વ્યાવહારિક સાધના અને આત્મ-ચિંતન ખંડ</h3>')
    html_parts.append('<h4>૩ સાધના પ્રયોગો :</h4><ul style="list-style:none; padding-left:14px; margin:2px 0 6px 0; font-size:10.5pt;">' + "".join([f"<li style='margin:3px 0;'>{cb.md_to_html(x)}</li>" for x in s["sadhana_prayog"]]) + '</ul>')
    html_parts.append('<h4>૫ આત્મપ્રશ્નો :</h4><ol>' + "".join([f"<li>{cb.md_to_html(x)}</li>" for x in s["atmaprashna"]]) + '</ol>')
    html_parts.append('<h4>૫ સાધના સૂત્રો :</h4><ol>' + "".join([f"<li><strong>{cb.md_to_html(x)}</strong></li>" for x in s["sadhana_sutra"]]) + '</ol>')
    html_parts.append('</div></div>')

html_parts.append('</body></html>')

html_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Shlokas_01_05.html")
with open(html_path, "w", encoding="utf-8") as f:
    f.write("\n".join(html_parts))
print("Saved HTML (01-05):", html_path)

pdf_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Shlokas_01_05.pdf")
pdf_updated_path = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Shlokas_01_05_Updated.pdf")
chrome_exe = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
subprocess.run([chrome_exe, "--headless", "--disable-gpu", f"--print-to-pdf={pdf_updated_path}", "--no-pdf-header-footer", html_path], check=True)
print("Saved PDF (01-05 Updated):", pdf_updated_path)
try:
    subprocess.run([chrome_exe, "--headless", "--disable-gpu", f"--print-to-pdf={pdf_path}", "--no-pdf-header-footer", html_path], check=True)
    print("Saved PDF (01-05):", pdf_path)
except Exception as e:
    print("Could not overwrite locked PDF:", e)
