"""Copy the Apps Script pages to the site root, adding the two site scripts to <head>.
Edit apps-script/*.html, then run:  python3 tools/build_root.py"""
import pathlib
root = pathlib.Path(__file__).resolve().parent.parent
TAG = '<head><script src="config.js"></script><script src="api.js"></script>'
for name in ['index', 'teacher'] + [f'lesson{i}' for i in range(1, 9)]:
    s = (root / 'apps-script' / f'{name}.html').read_text(encoding='utf-8')
    assert s.count('<head>') == 1, name
    (root / f'{name}.html').write_text(s.replace('<head>', TAG, 1), encoding='utf-8')
    print('built', name)
