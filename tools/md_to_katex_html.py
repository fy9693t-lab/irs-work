"""Render a Markdown file with $..$ / $$..$$ math to a standalone HTML page (KaTeX)."""
import re, sys, html, markdown
src, out, title = sys.argv[1], sys.argv[2], sys.argv[3]
text = open(src, encoding='utf-8').read()
store = []
def keep(m):
    store.append(m.group(0)); return f'@@M{len(store)-1}@@'
text = re.sub(r'\$\$.+?\$\$', keep, text, flags=re.S)
text = re.sub(r'(?<!\$)\$(?!\$).+?(?<!\\)\$', keep, text)
body = markdown.markdown(text, extensions=['tables'])
body = re.sub(r'@@M(\d+)@@', lambda m: html.escape(store[int(m.group(1))], quote=False), body)
page = f'''<!DOCTYPE html>
<html lang="zh"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<meta name="claude:search" content="A typeset study note on interest rate swap risk: how PV01 and three kinds of DV01 (par, zero, forward curve shifts) are computed, with numbered step-by-step proofs of why their sizes differ. Chinese text with rendered formulas and numeric tables, like a textbook page.">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/KaTeX/0.16.9/katex.min.css">
<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@400;700&family=Red+Hat+Display:wght@700&display=swap" rel="stylesheet">
<style>
:root{{color-scheme:light dark;--bg:light-dark(#ffffff,#0b1220);--ink:light-dark(#1b2333,#e6eaf2);--muted:light-dark(#5b6678,#a3adbf);--band:light-dark(#0b1f4b,#0b1f4b);--line:light-dark(#d9dee7,#2a3448);--acc:#e0115f;--soft:light-dark(#f3f5f9,#131c2e)}}
:root[data-theme=light]{{color-scheme:light}}:root[data-theme=dark]{{color-scheme:dark}}
*{{box-sizing:border-box;min-width:0}}
body{{margin:0;background:var(--bg);color:var(--ink);font:16.5px/1.7 "Noto Sans SC",system-ui,sans-serif;overflow-x:clip}}
header{{background:var(--band);color:#fff;padding:40px 18px 30px}}
header div,main{{max-width:900px;margin:0 auto}}
header h1{{font:700 clamp(28px,4.5vw,44px)/1.1 "Red Hat Display","Noto Sans SC",sans-serif;margin:0 0 10px}}
header p{{margin:0;opacity:.85}}
main{{padding:8px 18px 60px}}
main>h1{{display:none}}
h2{{font-size:24px;margin:44px 0 12px;padding-bottom:6px;border-bottom:2px solid var(--line)}}
h3{{font-size:19px;margin:28px 0 10px;color:var(--acc)}}
table{{border-collapse:collapse;width:100%;margin:12px 0 18px;font-size:15px;display:block;overflow-x:auto}}
th,td{{border-bottom:1px solid var(--line);padding:9px 10px;vertical-align:middle}}
th{{background:var(--soft);text-align:left;font-weight:700}}
td:first-child{{color:var(--muted);white-space:nowrap}}
.katex-display{{overflow-x:auto;overflow-y:hidden;padding:6px 0;margin:14px 0}}
strong{{color:var(--acc)}}
code{{background:var(--soft);padding:1px 5px;border-radius:4px;font-size:14px}}
ul{{padding-left:22px}}
</style></head><body>
<header><div><h1>{html.escape(title)}</h1><p>IRS-03 互换风险 · 10 年收 4%，1 亿，冲击 10bp</p></div></header>
<main>{body}</main>
<script src="https://cdnjs.cloudflare.com/ajax/libs/KaTeX/0.16.9/katex.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/KaTeX/0.16.9/contrib/auto-render.min.js"></script>
<script>{{renderMathInElement(document.querySelector('main'),{{delimiters:[{{left:'$$',right:'$$',display:true}},{{left:'$',right:'$',display:false}}],strict:false,throwOnError:false}})}}</script>
</body></html>'''
open(out, 'w', encoding='utf-8').write(page); print('ok', len(page))
