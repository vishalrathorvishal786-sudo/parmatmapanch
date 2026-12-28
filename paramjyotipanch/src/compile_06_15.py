import os
import re
import html
import subprocess

BASE = r"D:\parmatmapanchvinshika\paramjyotipanch"
FILES = [
    os.path.join(BASE, "SHLOKAS_01_10.md"),
    os.path.join(BASE, "SHLOKAS_11_15.md"),
]
OUT_HTML = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Shlokas_06_15.html")
OUT_PDF = os.path.join(BASE, "Param_Jyoti_Panchavimshatika_Shlokas_06_15.pdf")

DEV_DIGITS = str.maketrans("०१२३४५६७८९", "0123456789")


def inline_md(s: str) -> str:
    s = html.escape(s)
    # bold + italic ***...***
    s = re.sub(r"\*\*\*(.+?)\*\*\*", r"<strong><em>\1</em></strong>", s)
    # bold **...**
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    # italic *...*
    s = re.sub(r"\*(.+?)\*", r"<em>\1</em>", s)
    return s


def render_body(text: str) -> str:
    lines = text.splitlines()
    out = []
    para_buf = []
    quote_buf = []
    samanvaya_mode = False
    samanvaya_buf = []

    def flush_para():
        nonlocal para_buf
        if para_buf:
            joined = " ".join(x.strip() for x in para_buf if x.strip())
            if joined:
                out.append(f"<p>{inline_md(joined)}</p>")
            para_buf = []

    def flush_quote():
        nonlocal quote_buf
        if quote_buf:
            if samanvaya_mode:
                inner = "<br>".join(inline_md(x) for x in quote_buf if x.strip())
                out.append(f'<div class="samanvaya-box">{inner}</div>')
            else:
                inner = "<br>".join(inline_md(x) for x in quote_buf if x.strip())
                out.append(f'<div class="quote-box">{inner}</div>')
            quote_buf = []

    for raw in lines:
        ln = raw.strip()
        if not ln:
            flush_para()
            flush_quote()
            samanvaya_mode = False
            continue
        if ln in ("॥ समन्वय-सन्देशः ॥", "**॥ समन्वय-सन्देशः ॥**", "॥ સમન્વય-સંદેશ ॥", "**॥ સમન્વય-સંદેશ ॥**"):
            flush_para()
            flush_quote()
            out.append(f"<p class=\"samanvaya-hdr\">{inline_md(ln)}</p>")
            samanvaya_mode = True
            continue
        if ln.startswith(">"):
            flush_para()
            quote_buf.append(ln.lstrip(">").strip())
            continue
        flush_quote()
        samanvaya_mode = False
        para_buf.append(ln)

    flush_para()
    flush_quote()
    return "\n".join(out)


def parse_shlokas():
    shlokas = []
    for fp in FILES:
        text = open(fp, encoding="utf-8").read()
        parts = re.split(r"^# श्लोक ", text, flags=re.M)[1:]
        for p in parts:
            header_line = p.split("\n", 1)[0].strip()
            num_str, title = header_line.split(":", 1)
            num = int(num_str.strip().translate(DEV_DIGITS))
            if not (6 <= num <= 15):
                continue
            title = title.strip()
            av_sa = p.split("### अवतरणिका")[1].split("### अवतरणिका का अनुवाद")[0].strip()
            av_gu = p.split("### अवतरणिका का अनुवाद")[1].split("### मूल श्लोकः")[0].strip()
            mula = p.split("### मूल श्लोकः")[1].split("### गुर्जर काव्य")[0].strip()
            mula = "<br>".join(inline_md(ln.lstrip(">").strip()) for ln in mula.splitlines() if ln.strip())
            kavya = p.split("### गुर्जर काव्य")[1].split("### भावानुवाद")[0].strip()
            kavya = "<br>".join(inline_md(ln.lstrip(">").strip()) for ln in kavya.splitlines() if ln.strip())
            bhav = p.split("### भावानुवाद")[1].split("### परमरसवृत्तिः")[0].strip()
            vr_sa = p.split("### परमरसवृत्तिः")[1].split("### परमरसवृत्ति का अनुवाद")[0].strip()
            vr_gu = p.split("### परमरसवृत्ति का अनुवाद")[1].split("### व्यावहारिक साधना एवं आत्म-चिन्तन खण्ड")[0].strip()
            sadhana_block = p.split("### व्यावहारिक साधना एवं आत्म-चिन्तन खण्ड")[1].split("\n---")[0].strip()

            def extract_list(sec_hdr, next_hdr=None):
                sub = sadhana_block.split(sec_hdr)[1]
                if next_hdr:
                    sub = sub.split(next_hdr)[0]
                items = []
                for ln in sub.strip().splitlines():
                    ln = ln.strip()
                    m_bold = re.match(r"^\*\*(\d+)\.\s*(.+?)\s*\*\*\s*(.*)$", ln)
                    if m_bold:
                        items.append((m_bold.group(1), f"**{m_bold.group(2).strip()}** {m_bold.group(3).strip()}"))
                        continue
                    m = re.match(r"^(?:\*\*)?(\d+)\.\s+(.*)$", ln)
                    if m:
                        items.append((m.group(1), m.group(2).strip()))
                return items

            # Only keep ૩ સાધના પ્રયોગો and ૫ આત્મપ્રશ્નો — NO ૫ સાધના સૂત્રો (punch lines)!
            prayog = extract_list("- **૩ સાધના પ્રયોગો:**", "- **૫ આત્મપ્રશ્નો:**")
            prashna = extract_list("- **૫ આત્મપ્રશ્નો:**", "- **૫ સાધના સૂત્રો:**")

            shlokas.append({
                "num": num,
                "title": title,
                "av_sa": av_sa,
                "av_gu": av_gu,
                "mula": mula,
                "kavya": kavya,
                "bhav": bhav,
                "vr_sa": vr_sa,
                "vr_gu": vr_gu,
                "prayog": prayog,
                "prashna": prashna,
            })
    shlokas.sort(key=lambda x: x["num"])
    return shlokas


CSS = """
@page {
    size: A4;
    margin: 20mm 16mm 20mm 16mm;
    @top-left { content: "પરમજ્યોતિ પંચવિંશતિકા"; font-family: 'Nirmala UI', 'Noto Sans Gujarati', 'Noto Sans Devanagari', sans-serif; font-size: 9pt; color: #800020; border-bottom: 0.6pt solid #D8CBB8; padding-bottom: 3pt; width: 100%; }
    @top-right { content: ""; font-family: 'Nirmala UI', 'Noto Sans Gujarati', 'Noto Sans Devanagari', sans-serif; font-size: 9pt; color: #8B4513; border-bottom: 0.6pt solid #D8CBB8; padding-bottom: 3pt; }
    @bottom-left { content: "પરમજ્યોતિ પંચવિંશતિકા"; font-family: 'Nirmala UI', 'Noto Sans Gujarati', 'Noto Sans Devanagari', sans-serif; font-size: 8.5pt; color: #666666; border-top: 0.6pt solid #D8CBB8; padding-top: 3pt; }
    @bottom-center { content: "— " counter(page) " —"; font-family: 'Nirmala UI', 'Noto Sans Devanagari', sans-serif; font-size: 9pt; color: #444444; border-top: 0.6pt solid #D8CBB8; padding-top: 3pt; }
    @bottom-right { content: ""; font-family: 'Nirmala UI', 'Noto Sans Gujarati', 'Noto Sans Devanagari', sans-serif; font-size: 8.5pt; color: #666666; border-top: 0.6pt solid #D8CBB8; padding-top: 3pt; }
}
@page cover_page {
    @top-left { content: none; border: none; }
    @top-right { content: none; border: none; }
    @bottom-left { content: none; border: none; }
    @bottom-center { content: none; border: none; }
    @bottom-right { content: none; border: none; }
}
.cover-wrap { page: cover_page; page-break-after: always; }
body {
    font-family: 'Sanskrit Text', 'Shruti', 'Nirmala UI', 'Noto Sans Devanagari', 'Noto Sans Gujarati', sans-serif;
    color: #1e1e24;
    line-height: 1.62;
    font-size: 10.8pt;
}
.cover {
    text-align: center;
    padding: 80px 24px;
    border: 2px solid #800020;
    border-radius: 10px;
    margin-top: 120px;
    background: #FDFBF7;
    page-break-after: always;
}
.cover h1 { color: #800020; font-size: 24pt; margin: 12px 0; }
.cover h2 { color: #8B4513; font-size: 15pt; margin: 8px 0; font-weight: normal; }
.cover .sub { color: #005A5A; font-size: 12.5pt; margin-top: 24px; }
.page-break { page-break-after: always; }
h2.shloka-title { color: #800020; font-size: 13pt; text-align: center; margin: 4px 0 10px 0; }
.shloka-num { color: #8B4513; font-size: 11.5pt; font-weight: bold; text-align: center; }
h3.sec-sa { color: #800020; font-size: 11.2pt; margin: 10px 0 4px 0; }
h3.sec-gu { color: #005A5A; font-size: 11.2pt; margin: 10px 0 4px 0; }
p { text-align: justify; margin: 5.5px 0; }
.samanvaya-hdr { text-align: center; font-weight: bold; font-size: 12.2pt; color: #2E6B4E; margin: 14px 0 6px 0; }
.shloka-box { background: #FDF6E3; border: 1px solid #E6D5A9; border-radius: 6px; padding: 9px 14px; text-align: center; color: #19195A; font-size: 11.8pt; font-weight: bold; margin: 5px 0 9px 0; }
.kavya-box { background: #F9F6FF; border: 1px solid #DFD5F5; border-radius: 6px; padding: 8px 14px; text-align: center; color: #4B0082; font-size: 10.9pt; margin: 5px 0 9px 0; }
.bhav-box { border-left: 4px solid #005A5A; padding: 6px 12px; background: #F4FAFA; margin: 5px 0 9px 0; text-align: justify; }
.quote-box { background: #F8F5EE; border-left: 4px solid #8B4513; padding: 7px 14px; margin: 7px 0 8px 18px; color: #191955; font-size: 10.4pt; }
.samanvaya-box { background: #F0F7F4; border-left: 4px solid #2E6B4E; padding: 8px 14px; margin: 6px 0 10px 0; color: #1E3A2F; font-size: 10.3pt; text-align: justify; }
.sadhana-box { background: #FAFAFC; border: 1px solid #DDDDE6; border-radius: 6px; padding: 10px 14px; margin-top: 12px; page-break-inside: avoid; }
.sadhana-box h3 { margin: 0 0 6px 0; font-size: 12.4pt; font-weight: bold; color: #800020; }
.sadhana-box h4 { margin: 8px 0 4px 0; font-size: 11.4pt; font-weight: bold; color: #8B4513; }
.sadhana-box ul, .sadhana-box ol { margin: 2px 0 6px 0; padding-left: 20px; font-size: 10.2pt; }
.sadhana-box li { margin: 2.5px 0; }
"""


def build():
    shlokas = parse_shlokas()
    dynamic_pages_css = "\n".join(
        f"""@page shloka_{s["num"]} {{
    @top-right {{ content: "શ્લોક {s["num"]}"; }}
    @bottom-right {{ content: "શ્લોક {s["num"]}"; }}
}}
.shloka-sec-{s["num"]} {{ page: shloka_{s["num"]}; }}"""
        for s in shlokas
    )
    parts = [
        '<!DOCTYPE html><html lang="gu"><head><meta charset="utf-8">',
        '<title>પરમજ્યોતિ પંચવિંશતિકા — શ્લોક 6 થી 15</title>',
        f'<style>{CSS}\n{dynamic_pages_css}</style></head><body>',
        '<div class="cover-wrap"><div class="cover">',
        '<h2>॥ श्री परमात्मने नमः ॥</h2>',
        '<h1>પરમજ્યોતિ પંચવિંશતિકા</h1>',
        '<h2>શ્લોક 6 થી 15</h2>',
        '<div class="sub">परमरसवृत्तिः • शिखरिणी गुर्जर काव्य • सरल रसाल गुजराती अनुवाद<br>समन्वय-सन्देशः • साधना-प्रयोग एवं आत्मप्रश्न</div>',
        '</div></div>',
    ]

    for idx, s in enumerate(shlokas):
        cls = f'shloka-sec-{s["num"]}' + (" page-break" if idx < len(shlokas) - 1 else "")
        prayog_html = "".join(
            f"<li><strong>{num}. </strong>{inline_md(txt)}</li>"
            for num, txt in s["prayog"]
        )
        prashna_html = "".join(
            f"<li>{inline_md(txt)}</li>"
            for _, txt in s["prashna"]
        )
        parts.append(f'''<div class="{cls}">
<div class="shloka-num">શ્લોક {s["num"]}</div>
<h2 class="shloka-title">{html.escape(s["title"])}</h2>
<h3 class="sec-sa">अवतरणिका</h3>
{render_body(s["av_sa"])}
<h3 class="sec-gu">અવતરણિકાનો અનુવાદ</h3>
{render_body(s["av_gu"])}
<h3 class="sec-sa" style="text-align:center;">मूल श्लोकः</h3>
<div class="shloka-box">{s["mula"]}</div>
<h3 class="sec-sa" style="text-align:center; color:#8B4513;">ગુર્જર કાવ્ય</h3>
<div class="kavya-box">{s["kavya"]}</div>
<h3 class="sec-gu">ભાવાનુવાદ</h3>
<div class="bhav-box">{inline_md(s["bhav"])}</div>
<h3 class="sec-sa">परमरसवृत्तिः</h3>
{render_body(s["vr_sa"])}
<h3 class="sec-gu">પરમરસવૃત્તિનો અનુવાદ</h3>
{render_body(s["vr_gu"])}
<div class="sadhana-box">
<h3 class="sec-sa" style="margin-top:0;">વ્યાવહારિક સાધના અને આત્મ-ચિંતન ખંડ</h3>
<h4>૩ સાધના પ્રયોગો :</h4>
<ul style="list-style:none; padding-left:10px;">{prayog_html}</ul>
<h4>૫ આત્મપ્રશ્નો :</h4>
<ol>{prashna_html}</ol>
</div>
</div>''')

    parts.append("</body></html>")
    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write("\n".join(parts))
    print("Saved HTML:", OUT_HTML)

    tmp_profile = os.path.join(os.environ.get("TEMP", r"C:\Temp"), "chrome_pdf_06_15")
    chrome_exe = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    subprocess.run(
        [
            chrome_exe,
            "--headless",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--user-data-dir={tmp_profile}",
            f"--print-to-pdf={OUT_PDF}",
            "file:///" + OUT_HTML.replace("\\", "/"),
        ],
        check=True,
    )
    print("Saved PDF:", OUT_PDF, "Size:", os.path.getsize(OUT_PDF))


if __name__ == "__main__":
    build()
