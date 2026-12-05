"""Gabungkan src/core.js + src/template-fill.js ke src/template.html -> index.html (satu file, siap publish).

Hash SHA-256 setiap <script> inline dihitung di sini dan dimasukkan ke CSP,
sehingga browser hanya menjalankan skrip yang memang ada di halaman ini.
"""
import base64
import hashlib
import re
from pathlib import Path

root = Path(__file__).parent
tpl = (root / 'src' / 'template.html').read_text(encoding='utf-8')
js = lambda name: (root / 'src' / name).read_text(encoding='utf-8').replace('</script', '<\\/script')
core = js('core.js') + '\n' + js('template-fill.js')
# Akhir baris diseragamkan ke LF supaya hash sama di laptop (CRLF) dan di GitHub (LF).
html = tpl.replace('/*CORE*/', core).replace('\r\n', '\n')

inline = re.findall(r'<script>(.*?)</script>', html, flags=re.S)
hashes = ' '.join(
    "'sha256-" + base64.b64encode(hashlib.sha256(s.encode('utf-8')).digest()).decode() + "'"
    for s in inline
)
marker = "script-src 'self' CSP_SCRIPT_HASHES"
if html.count(marker) != 1:
    raise SystemExit(f'Penanda "{marker}" harus ada tepat satu kali di template.html')
html = html.replace(marker, "script-src 'self' " + hashes)

(root / 'index.html').write_text(html, encoding='utf-8', newline='\n')
print(f'index.html dibuat ({len(inline)} skrip inline di-hash untuk CSP)')
