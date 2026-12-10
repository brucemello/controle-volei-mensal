#!/usr/bin/env bash
# Monta build/web (PWA para o GitHub Pages) a partir da mesma interface do Apps Script (src/Index.html).
set -euo pipefail
cd "$(dirname "$0")/.."
rm -rf build/web && mkdir -p build/web
cp -r web/* build/web/
SHA="${GITHUB_SHA:-$(git rev-parse HEAD 2>/dev/null || echo local)}"
VER="${SHA:0:7} · $(TZ=America/Sao_Paulo date '+%d/%m %H:%M')"
python3 - "$VER" "${DEPLOYMENT_ID:-}" <<'PY'
import sys
import json, re
ver, api = sys.argv[1], sys.argv[2]
api = api.strip()
api = ('https://script.google.com/macros/s/' + api + '/exec') if re.fullmatch(r'[\w-]{20,}', api) else ''
print('API_URL:', 'da implantação' if api else 'fixa do config.js')
s = open('src/Index.html', encoding='utf-8').read()
head = '''<meta charset="utf-8">
<title>Vôlei – Cobrança</title>
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover, maximum-scale=1">
<link rel="manifest" href="manifest.webmanifest">
<link rel="icon" href="icons/favicon.png">
<link rel="apple-touch-icon" href="icons/apple-touch-icon.png">
<meta name="theme-color" content="#0f172a">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="apple-mobile-web-app-title" content="Vôlei">'''
assert '<base target="_top">' in s
s = s.replace('<meta charset="utf-8">\n', '', 1)
s = s.replace('<base target="_top">', head, 1)
s = s.replace('<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1">\n', '', 1)
marca = '<script>\nlet D = null'
assert marca in s
s = s.replace(marca, '<script src="config.js"></script>\n<script>window.VERSAO_WEB = %r;</script>\n<script src="api.js"></script>\n' % ver + marca, 1)
open('build/web/index.html', 'w', encoding='utf-8').write(s)
for f, a, b in [('sw.js', '__VERSAO__', ver.replace(' ', ''))] + ([('config.js', 'window.API_URL = ', 'window.API_URL = ' + json.dumps(api) + ' || ')] if api else []):
    p = 'build/web/' + f
    txt = open(p, encoding='utf-8').read()
    assert a in txt, f
    open(p, 'w', encoding='utf-8').write(txt.replace(a, b))
print('build/web pronto · ' + ver)
PY
touch build/web/.nojekyll
