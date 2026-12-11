"""Writes google-apps-script/نسخ-الأكواد.html: a page with copy buttons for Code.gs and Index."""
import json, os
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
rd = lambda p: open(os.path.join(root, p), encoding='utf-8').read()
J = lambda t: json.dumps(t, ensure_ascii=False).replace('</', '<\\/').replace('<!--', '<\\!--')
out = rd('tools/copy_page.tpl.html').replace('@@GS@@', J(rd('google-apps-script/Code.gs'))).replace('@@IDX@@', J(rd('google-apps-script/Index.html')))
open(os.path.join(root, 'google-apps-script/نسخ-الأكواد.html'), 'w', encoding='utf-8').write(out)
print('google-apps-script/نسخ-الأكواد.html', round(len(out.encode()) / 1024), 'KB')
