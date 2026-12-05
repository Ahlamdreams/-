#!/usr/bin/env python3
"""يبني من مجلد src ملفاً واحداً مستقلاً (CSS و JS بداخله) ويكتبه في:
   index.html  (للفتح مباشرة من الجهاز)
   google-apps-script/index.html  (للصق في Google Apps Script)
المكتبات تُحمّل من الإنترنت، وإذا لم يتوفر الإنترنت تُحمّل من مجلد lib بجانب الملف."""
import os, re
D = os.path.dirname(os.path.abspath(__file__))
read = lambda n: open(os.path.join(D, 'src', n), encoding='utf-8').read()
html, css, js = read('index.html'), read('style.css'), read('app.js')
CDN = '''<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<script>
  window.PDF_WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  if (!window.XLSX || !window.pdfjsLib) { window.PDF_WORKER = 'lib/pdf.worker.min.js'; document.write('<script src="lib/xlsx.full.min.js"><\\/script><script src="lib/pdf.min.js"><\\/script>'); }
</script>'''
html = re.sub(r'<link rel="stylesheet" href="style.css[^"]*">', lambda m: '<style>\n' + css + '\n</style>', html)
html = re.sub(r'<script src="lib/xlsx.full.min.js"></script>\s*<script src="lib/pdf.min.js"></script>', lambda m: CDN, html)
html = re.sub(r'<script src="app.js[^"]*"></script>', lambda m: '<script>\n' + js + '\n</script>', html)
assert 'app.js?' not in html and 'href="style.css' not in html
os.makedirs(os.path.join(D, 'google-apps-script'), exist_ok=True)
for out in ('index.html', os.path.join('google-apps-script', 'index.html')):
    open(os.path.join(D, out), 'w', encoding='utf-8').write(html)
print('OK', len(html), 'bytes')
