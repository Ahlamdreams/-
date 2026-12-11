"""Build a self-contained page (logo + sounds inlined) for Google Apps Script or offline use.
Usage: python3 tools/build_gas.py   -> google-apps-script/Index.html and offline/تحدي-الوعي-الصحي.html"""
import base64, os, re, subprocess, tempfile
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
src = open(os.path.join(root, 'index.html'), encoding='utf-8').read()
tmp = tempfile.mkdtemp()
def b64(path): return base64.b64encode(open(path, 'rb').read()).decode()
# logo: smaller jpeg
logo = os.path.join(tmp, 'logo.jpg')
subprocess.run(['ffmpeg', '-v', 'error', '-y', '-i', os.path.join(root, 'logo.jpeg'), '-vf', "scale='min(480,iw)':-2", '-q:v', '4', logo], check=True)
logo_uri = 'data:image/jpeg;base64,' + b64(logo)
# sounds: mono, lower bitrate
snd = {}
for f in sorted(os.listdir(os.path.join(root, 'sounds'))):
    if not f.endswith('.mp3'): continue
    out = os.path.join(tmp, f)
    subprocess.run(['ffmpeg', '-v', 'error', '-y', '-i', os.path.join(root, 'sounds', f), '-ac', '1', '-ar', '32000', '-b:a', '48k', out], check=True)
    snd[f[:-4]] = 'data:audio/mpeg;base64,' + b64(out)
s = src.replace('logo.jpeg', logo_uri)
s = s.replace("new Audio('sounds/'+k+'.mp3')", "new Audio(SNDDATA[k])")
assert 'SNDDATA[k]' in s
js = 'const SNDDATA=' + '{' + ','.join(f'{k}:"{v}"' for k, v in snd.items()) + '};\n'
s = s.replace('function au(k){', js + 'function au(k){', 1)
s = s.replace('مع تسجيل الدخول إلى Claude بحساب يملك صلاحية فتحها', '(لا يلزم أي تسجيل دخول، ويلزم اتصال بالإنترنت)')
s = s.replace('حالة الاتصال: <b>${!room?\'هذا الجهاز يعمل وحده (لا يمكنه الاتصال بأجهزة أخرى)\'', 'حالة الاتصال: <b>${!room?\'هذا الجهاز يعمل وحده (ربط الأجهزة يعمل عند فتح الصفحة من رابط Google Apps Script)\'')
# Apps Script's editor treats "//" inside <script> as a comment start and cuts the line, and base64 can contain "//":
# inside scripts write every "/" of the embedded data as "\/" (same value in JS strings and template literals).
def esc_script(html):
    out, pos = [], 0
    for m in re.finditer(r'<script>(.*?)</script>', html, re.S):
        body = re.sub(r'data:[a-z]+/[a-z+.-]+;base64,[A-Za-z0-9+/=]+', lambda d: d.group(0).replace('/', '\\/'), m.group(1))
        out.append(html[pos:m.start(1)]); out.append(body); pos = m.end(1)
    out.append(html[pos:]); return ''.join(out)
s = esc_script(s)
assert '//' not in ''.join(re.findall(r'<script>(.*?)</script>', s, re.S)).replace('https://', '')
adapter = open(os.path.join(root, 'tools', 'gas-room.js'), encoding='utf-8').read()
i = s.index('<script>')
s = s[:i] + '<script>\n' + adapter + '</script>\n' + s[i:]
for path in ['google-apps-script/Index.html', 'offline/تحدي-الوعي-الصحي.html']:
    full = os.path.join(root, path); os.makedirs(os.path.dirname(full), exist_ok=True)
    open(full, 'w', encoding='utf-8').write(s)
    print(path, round(len(s.encode()) / 1024), 'KB')

exec(open(os.path.join(root, 'tools/copy_page.py')).read())
