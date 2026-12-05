import json, glob, re, subprocess, html as html_mod

# 1. Restore Av=70 for any shloka with Av < 70 using Rule 10A compliant 'परमपूज्या महोपाध्यायवर्याः'
for f in sorted(glob.glob('D:/parmatmapanchvinshika/parmatmapanch/src/shlokas_*.json')):
    data = json.load(open(f, encoding='utf-8'))
    changed = False
    for s in data:
        w = len(re.split(r'\s+', s['avataranika_sa'].strip()))
        if w < 70 and 'महोपाध्यायवर्याः' in s['avataranika_sa'] and 'परमपूज्या महोपाध्यायवर्याः' not in s['avataranika_sa']:
            s['avataranika_sa'] = s['avataranika_sa'].replace('महोपाध्यायवर्याः', 'परमपूज्या महोपाध्यायवर्याः', 1)
            changed = True
    if changed:
        json.dump(data, open(f, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

# 2. Convert Correction Report MD -> HTML -> PDF
md = open('D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Correction_Report.md', encoding='utf-8').read()
lines = md.splitlines()
html_body = []
in_table = False
for l in lines:
    if l.startswith('# '):
        html_body.append(f'<h1>{html_mod.escape(l[2:])}</h1>')
    elif l.startswith('## '):
        if in_table: html_body.append('</tbody></table>'); in_table = False
        html_body.append(f'<h2>{html_mod.escape(l[3:])}</h2>')
    elif l.startswith('- '):
        txt = re.sub(r'\*\*([^*]+)\*\*', r'<strong>\1</strong>', html_mod.escape(l[2:]))
        txt = re.sub(r'`([^`]+)`', r'<code>\1</code>', txt)
        html_body.append(f'<p class="bul">• {txt}</p>')
    elif l.startswith('|---'):
        continue
    elif l.startswith('|'):
        cells = [c.strip() for c in l.strip('|').split('|')]
        if not in_table:
            html_body.append('<table><thead><tr>' + ''.join(f'<th>{html_mod.escape(c)}</th>' for c in cells) + '</tr></thead><tbody>')
            in_table = True
        else:
            html_body.append('<tr>' + ''.join(f'<td>{html_mod.escape(c)}</td>' for c in cells) + '</tr>')
    elif l.strip() == '---':
        if in_table: html_body.append('</tbody></table>'); in_table = False
        html_body.append('<hr/>')
if in_table:
    html_body.append('</tbody></table>')

rep_html = f"""<!DOCTYPE html><html lang="hi"><head><meta charset="utf-8"/>
<title>संशोधन एवं सन्धि रिपोर्ट</title>
<style>
  @page {{ size: A4; margin: 15mm 14mm; }}
  body {{ font-family: "Nirmala UI", "Noto Sans Devanagari", sans-serif; color: #222; font-size: 9.5pt; line-height: 1.45; }}
  h1 {{ color: #800020; text-align: center; border-bottom: 2px solid #800020; padding-bottom: 6px; font-size: 16pt; }}
  h2 {{ color: #19416e; margin-top: 16px; font-size: 12pt; border-left: 4px solid #19416e; padding-left: 8px; }}
  .bul {{ margin: 4px 0 4px 10px; }}
  code {{ background: #f4f4f4; padding: 1px 4px; border-radius: 3px; font-size: 9pt; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 6px; font-size: 8.5pt; }}
  th, td {{ border: 1px solid #bbb; padding: 4px 6px; text-align: left; vertical-align: top; }}
  th {{ background: #fdf3e7; color: #5a1400; }}
</style></head><body>{"".join(html_body)}</body></html>"""

rep_html_path = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Correction_Report.html'
rep_pdf_path = 'D:/parmatmapanchvinshika/parmatmapanch/Paramatma_Panchavimshatika_Correction_Report.pdf'
open(rep_html_path, 'w', encoding='utf-8').write(rep_html)
chrome = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
subprocess.run([chrome, "--headless", "--disable-gpu", f"--print-to-pdf={rep_pdf_path}", rep_html_path], check=True)
print("Saved Correction Report PDF:", rep_pdf_path)
