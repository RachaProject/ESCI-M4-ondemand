"""Copy the Apps Script pages to the site root, adding the two site scripts to <head>.
Edit apps-script/*.html, then run:  python3 tools/build_root.py"""
import pathlib, hashlib
root = pathlib.Path(__file__).resolve().parent.parent
V = hashlib.sha1((root / 'api.js').read_bytes() + (root / 'config.js').read_bytes()).hexdigest()[:8]   # a new page never runs with an old cached api.js
TAG = f'<head><script src="config.js?v={V}"></script><script src="api.js?v={V}"></script>'
for name in ['index', 'teacher'] + [f'lesson{i}' for i in range(1, 9)]:
    s = (root / 'apps-script' / f'{name}.html').read_text(encoding='utf-8')
    assert s.count('<head>') == 1, name
    (root / f'{name}.html').write_text(s.replace('<head>', TAG, 1), encoding='utf-8')
    print('built', name)
