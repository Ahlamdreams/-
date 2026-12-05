#!/usr/bin/env python3
"""يبني من مجلد src ملفاً واحداً مستقلاً (CSS و JS بداخله) ويكتبه في:
   index.html  (للفتح مباشرة من الجهاز)
   google-apps-script/index.html  (للصق في Google Apps Script)
المكتبات تُحمّل من الإنترنت، وإذا لم يتوفر الإنترنت تُحمّل من مجلد lib بجانب الملف."""
import os, re, base64
D = os.path.dirname(os.path.abspath(__file__))
read = lambda n: open(os.path.join(D, 'src', n), encoding='utf-8').read()
html, css, js = read('index.html'), read('style.css'), read('app.js')
CDN = '''<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<script>
  window.PDF_WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  if (!window.XLSX || !window.pdfjsLib) {
    window.PDF_WORKER = 'lib/pdf.worker.min.js';
    ['lib/xlsx.full.min.js', 'lib/pdf.min.js'].forEach(function (u) { var e = document.createElement('script'); e.src = u; document.head.appendChild(e); });
  }
</script>'''
html = re.sub(r'<link rel="stylesheet" href="style.css[^"]*">', lambda m: '<style>\n' + css + '\n</style>', html)
html = re.sub(r'<script src="lib/xlsx.full.min.js"></script>\s*<script src="lib/pdf.min.js"></script>', lambda m: CDN, html)
# الكود يُرمَّز بحروف وأرقام فقط (base64url) حتى لا يغيّره النسخ أو Google Apps Script
b64 = base64.urlsafe_b64encode(js.encode('utf-8')).decode('ascii')
chunks = ",\n".join("'" + b64[i:i + 100] + "'" for i in range(0, len(b64), 100))
loader = """<script>
(function () {
  var B = [
""" + chunks + """
  ].join('').replace(/-/g, '+').replace(/_/g, '/');
  var bin = atob(B), u = new Uint8Array(bin.length);
  for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  var s = document.createElement('script');
  s.textContent = new TextDecoder('utf-8').decode(u);
  document.body.appendChild(s);
})();
</script>"""
html = re.sub(r'<script src="app.js[^"]*"></script>', lambda m: loader, html)
assert 'app.js?' not in html and 'href="style.css' not in html
os.makedirs(os.path.join(D, 'google-apps-script'), exist_ok=True)
for out in ('index.html', os.path.join('google-apps-script', 'index.html')):
    open(os.path.join(D, out), 'w', encoding='utf-8').write(html)
print('OK', len(html), 'bytes')
