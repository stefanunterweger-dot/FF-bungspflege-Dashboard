#!/usr/bin/env python3
"""Baut die App zu einer einzigen, offline lauffähigen HTML-Datei."""
from pathlib import Path
root = Path(__file__).parent
src = root / 'src'
html = (src / 'index.html').read_text(encoding='utf-8')
css = (src / 'app.css').read_text(encoding='utf-8') + '\n' + (src / 'print.css').read_text(encoding='utf-8')
js = '\n'.join((src / f).read_text(encoding='utf-8') for f in ['xlsx.js', 'model.js', 'merge.js', 'app.js', 'print.js'])
jszip = (root / 'vendor' / 'jszip.min.js').read_text(encoding='utf-8')
import base64
def uri(f): return 'data:image/svg+xml;base64,' + base64.b64encode((src / 'assets' / f).read_bytes()).decode()
logos = f'<img src="{uri("wappen.svg")}" alt="Wappen"><span class="sep"></span><img src="{uri("logo-feuerwehr.svg")}" alt="Feuerwehr">'
html = html.replace('__LOGOS__', logos)
js = js.replace('__LOGOS_JS__', logos.replace("'", "\\'"))
for a, b in [('/*CSS*/', css), ('/*JSZIP*/', jszip), ('/*JS*/', js.replace('</script', '<\\/script'))]:
    assert a in html, a
    html = html.replace(a, b, 1)
out = root / 'Uebungsbuch.html'
out.write_text(html, encoding='utf-8')
(root / 'index.html').write_text(html, encoding='utf-8')  # für GitHub Pages
print(out, len(html) // 1024, 'KB')
