from pathlib import Path
import json
import os
import sys
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / 'src'
OUT = Path(os.environ.get('V5_PAGES_OUT', str(ROOT / 'site'))).resolve()
API_BASE = os.environ.get('WMS_API_BASE', '').strip().rstrip('/')

if not API_BASE:
    raise SystemExit('Set WMS_API_BASE to the deployed Cloudflare Worker origin, e.g. https://import-wms-api.example.workers.dev')
parsed = urlparse(API_BASE)
if parsed.scheme != 'https' or not parsed.netloc or parsed.path not in ('', '/') or parsed.query or parsed.fragment:
    raise SystemExit('WMS_API_BASE must be an HTTPS origin without a path, query, or fragment.')

index = (SRC / 'Index.html').read_text(encoding='utf-8')
styles = (SRC / 'Styles.html').read_text(encoding='utf-8')
app = (SRC / 'App.html').read_text(encoding='utf-8')
views = (SRC / 'Views.html').read_text(encoding='utf-8')

index = index.replace("<?!= include('Styles') ?>", styles)
index = index.replace('<link rel="manifest" href="?manifest"/>', '<link rel="manifest" href="./manifest.json"/>')
config = '<script>window.WMS_SW_URL="./sw.js";window.WMS_API_BASE=' + json.dumps(API_BASE) + ';</script>\n'
index = index.replace("<?!= include('App') ?>", config + app)
index = index.replace("<?!= include('Views') ?>", views)
index = index.replace('Google Apps Script + PWA', 'GitHub Pages + GAS Sheets')
index = index.replace('v1.0.0 · GAS PWA', 'V5 · GitHub Pages + GAS Sheets')
if '<?!=' in index:
    raise SystemExit('Unresolved Apps Script template include in static PWA build.')

OUT.mkdir(parents=True, exist_ok=True)
(OUT / 'index.html').write_text(index, encoding='utf-8')
(OUT / 'manifest.json').write_text(json.dumps({
    'name': 'Import WMS — ERP Gudang Importir',
    'short_name': 'Import WMS',
    'description': 'PWA ERP gudang importir — frontend GitHub Pages, backend GAS + Google Sheets.',
    'start_url': './',
    'scope': './',
    'display': 'standalone',
    'background_color': '#f1f5f9',
    'theme_color': '#0b2545',
    'icons': [{
        'src': "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='14' fill='%230b2545'/%3E%3Cpath d='M16 20h32v7H34v15h14v7H16v-7h14V27H16z' fill='%2338bdf8'/%3E%3C/svg%3E",
        'sizes': 'any', 'type': 'image/svg+xml', 'purpose': 'any maskable'
    }]
}, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
(OUT / 'sw.js').write_text("""const CACHE='import-wms-v5-shell-v1';
const ASSETS=['./','./index.html','./manifest.json'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(ASSETS)));self.skipWaiting()});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{if(e.request.method!=='GET'||new URL(e.request.url).origin!==self.location.origin)return;e.respondWith(fetch(e.request).then(r=>{const copy=r.clone();caches.open(CACHE).then(c=>c.put(e.request,copy));return r;}).catch(()=>caches.match(e.request).then(r=>r||caches.match('./index.html'))));});
""", encoding='utf-8')
print(f'Built V5 GitHub Pages PWA: {OUT}')
print(f'API base: {API_BASE}')
