"""Gabungkan src/core.js ke src/template.html -> index.html (satu file, siap publish)."""
from pathlib import Path
root = Path(__file__).parent
tpl = (root / 'src' / 'template.html').read_text(encoding='utf-8')
core = (root / 'src' / 'core.js').read_text(encoding='utf-8').replace('</script', '<\\/script')
(root / 'index.html').write_text(tpl.replace('/*CORE*/', core), encoding='utf-8')
print('index.html dibuat')
