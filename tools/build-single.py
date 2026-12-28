#!/usr/bin/env python3
"""Build ONE self-contained HTML file from app/ (no network, file:// double-click).

- CSS inlined, fonts as data URIs.
- manifest/styles/shapes/formula/app inlined as scripts.
- The 41 sheet data files are embedded gzip+base64 and decompressed lazily
  on first open of each sheet (same lazy behaviour as the multi-file app),
  so opening the file stays light.
- Stamp images embedded as data URIs in window.__MEDIA.
No document, value or formula is changed; only the loading mechanism.
"""
import base64, gzip, hashlib, json, os, re, sys
from datetime import datetime
from zoneinfo import ZoneInfo

APP = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'app')
OUTDIR = os.path.expanduser('~/workspace/your_files')
os.makedirs(OUTDIR, exist_ok=True)

def read(p):
    with open(os.path.join(APP, p), 'rb') as f:
        return f.read()

def b64(data):
    return base64.b64encode(data).decode()

# --- CSS with fonts as data URIs ---
css = read('style.css').decode('utf-8')
def font_repl(m):
    path = m.group(1)
    return "url(data:font/ttf;base64,%s)" % b64(read(path))
css, nfonts = re.subn(r"url\('(fonts/[^']+)'\)", font_repl, css)
assert nfonts == 7, nfonts
assert 'url(' not in css.replace('url(data:', ''), 'external url left in css'

# --- media map ---
media = {}
for name in sorted(os.listdir(os.path.join(APP, 'media'))):
    mime = 'image/png' if name.endswith('.png') else 'image/jpeg'
    media[name] = 'data:%s;base64,%s' % (mime, b64(read('media/' + name)))
assert len(media) == 11, media.keys()

# --- sheet data: gzip + base64, lazy ---
sheets_b64 = []
for i in range(41):
    if i == 8:
        # sheet 8 is split into 3 chunk files; reassemble the original text
        chunks = []
        for k in (1, 2, 3):
            part = read('data/sheet-08-part%d.js' % k).decode('utf-8')
            chunks.append(json.loads(part[part.index('push(') + 5:part.rindex(')')]))
        raw = ''.join(chunks).encode('utf-8')
    else:
        raw = read('data/sheet-%02d.js' % i)
    sheets_b64.append(b64(gzip.compress(raw, 9)))

# --- app.js patches (loading mechanism only) ---
app = read('app.js').decode('utf-8')

old_tail = """      res(d);
    };
    // sheet 8 data is split into 3 parts (each part pushes a text chunk)
    const srcs = i === 8
      ? [1, 2, 3].map(k => 'data/sheet-08-part' + k + '.js')
      : ['data/sheet-' + String(i).padStart(2, '0') + '.js'];
    const loadNext = idx => {
      if (idx >= srcs.length) {
        if (i === 8) { (0, eval)(window.__S8.join('')); delete window.__S8; }
        finish();
        return;
      }
      const sc = document.createElement('script');
      sc.src = srcs[idx];
      sc.onload = () => loadNext(idx + 1);
      sc.onerror = rej;
      document.head.appendChild(sc);
    };
    loadNext(0);
  });"""
new_tail = """      res(d);
    };
    (async () => {
      const bin = atob(window.__SHEET_B64[i]);
      const bytes = new Uint8Array(bin.length);
      for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
      const text = await new Response(stream).text();
      (0, eval)(text);
      finish();
    })().catch(rej);
  });"""
assert app.count(old_tail) == 1
app = app.replace(old_tail, new_tail)

old_img = 'src="media/blip${sh.pic}.${ext}"'
new_img = 'src="${(window.__MEDIA || {})[\'blip\' + sh.pic + \'.\' + ext] || \'media/blip\' + sh.pic + \'.\' + ext}"'
assert app.count(old_img) == 1
app = app.replace(old_img, new_img)
assert 'data/sheet-' not in app

for name, code in [('app.js', app)]:
    assert '</script' not in code.lower(), name

parts = []
for p in ['data/manifest.js', 'data/styles.js', 'data/shapes.js', 'formula.js']:
    code = read(p).decode('utf-8')
    assert '</script' not in code.lower(), p
    parts.append(code)

index = read('index.html').decode('utf-8')
body = index.split('<body>', 1)[1].split('<script src="data/manifest.js">', 1)[0]
title = re.search(r'<title>(.*?)</title>', index).group(1)

stamp = datetime.now(ZoneInfo('Europe/Paris')).strftime('%Y-%m-%d_%H-%M')
fname = '%s_مكتب-المحاسب-2026-فارغ.html' % stamp
out = os.path.join(OUTDIR, fname)

html = []
html.append('<!DOCTYPE html>\n<html lang="ar" dir="rtl">\n<head>\n<meta charset="utf-8">\n')
html.append('<meta name="viewport" content="width=device-width, initial-scale=1">\n')
html.append('<title>%s</title>\n' % title)
html.append('<style>\n%s\n</style>\n</head>\n<body>' % css)
html.append(body)
html.append('<script>window.__MEDIA=%s;</script>\n' % json.dumps(media))
html.append('<script>window.__SHEET_B64=%s;</script>\n' % json.dumps(sheets_b64))
for code in parts:
    html.append('<script>\n%s\n</script>\n' % code)
html.append('<script>\n%s\n</script>\n</body>\n</html>\n' % app)

data = ''.join(html).encode('utf-8')
with open(out, 'wb') as f:
    f.write(data)
print(out)
print(len(data))
print(hashlib.sha256(data).hexdigest())
