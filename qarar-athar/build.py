"""يبني index.html من src/page.html و src/app.js.

لماذا؟ محرر Google Apps Script يغيّر بعض الرموز داخل السكربتات في ملفات HTML
(مثل // داخل النصوص)، فيتعطل الكود. لذلك نضع كود الصفحة مُرمّزاً (base64url)
داخل index.html، فلا يغيّره Apps Script، ويفكّه المتصفح ويشغّله كما هو.
عدّلي src/app.js أو src/page.html ثم شغّلي:  python3 build.py
"""
import base64, pathlib
root = pathlib.Path(__file__).parent
page = (root / 'src' / 'page.html').read_text(encoding='utf8')
app = (root / 'src' / 'app.js').read_text(encoding='utf8')
b = base64.b64encode(app.encode('utf8')).decode().replace('+', '-').replace('/', '_')
loader = ('<script>\n(function(){\n'
          '  /* كود المنصة مُرمّز حتى لا يغيّره Apps Script — المصدر المقروء في src/app.js */\n'
          '  var b = "' + b + '";\n'
          '  b = b.split("-").join("+").split("_").join(String.fromCharCode(47));\n'
          '  var bin = atob(b), u = new Uint8Array(bin.length);\n'
          '  for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);\n'
          '  var s = document.createElement("script");\n'
          '  s.text = new TextDecoder("utf-8").decode(u);\n'
          '  document.body.appendChild(s);\n'
          '})();\n</script>')
assert '<!--APP_SCRIPT-->' in page
(root / 'index.html').write_text(page.replace('<!--APP_SCRIPT-->', loader), encoding='utf8')
print('index.html built:', len(page) + len(loader), 'chars')
