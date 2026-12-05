#!/usr/bin/env python3
"""يبني ملفاً واحداً google-apps-script/index.html (CSS و JS بداخله، والمكتبات من الإنترنت) للصقه في Google Apps Script."""
import os, re
D = os.path.dirname(os.path.abspath(__file__))
read = lambda n: open(os.path.join(D, n), encoding='utf-8').read()
html, css, js = read('index.html'), read('style.css'), read('app.js')
CDN = '''<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<script>window.PDF_WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';</script>'''
html = re.sub(r'<link rel="stylesheet" href="style.css[^"]*">', lambda m: '<style>\n' + css + '\n</style>', html)
html = re.sub(r'<script src="lib/xlsx.full.min.js"></script>\s*<script src="lib/pdf.min.js"></script>', lambda m: CDN, html)
html = re.sub(r'<script src="app.js[^"]*"></script>', lambda m: '<script>\n' + js + '\n</script>', html)
assert 'lib/' not in html.replace("'lib/pdf.worker.min.js'", '') and 'app.js?' not in html
os.makedirs(os.path.join(D, 'google-apps-script'), exist_ok=True)
open(os.path.join(D, 'google-apps-script', 'index.html'), 'w', encoding='utf-8').write(html)
print('OK', len(html), 'bytes')
