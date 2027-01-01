"""Build the site pages from apps-script/*.html:  python3 tools/build_root.py
- lessons 1-8 -> this repo's root, with the two site scripts added to <head>
- home page and teacher page -> the repo RachaProject/krupalm (folder ../krupalm); the old addresses here only send people there"""
import hashlib, pathlib
root = pathlib.Path(__file__).resolve().parent.parent; front = root.parent / 'krupalm'
api = (root / 'api.js').read_text(encoding='utf-8'); cfg = (root / 'config.js').read_text(encoding='utf-8')
assert cfg.count("home: '/krupalm/',") == 1
cfg2 = cfg.replace("home: '/krupalm/',", "home: '/krupalm/',\n  base: '/ESCI-M4-ondemand/',   // lessons and exam rooms live there\n  link: 'https://rachaproject.github.io/krupalm/',", 1).replace("'videos/", "'/ESCI-M4-ondemand/videos/")
tag = lambda c: (lambda v: f'<head><script src="config.js?v={v}"></script><script src="api.js?v={v}"></script>')(hashlib.sha1((api + c).encode()).hexdigest()[:8])   # a new page never runs with an old cached api.js
def page(name, c):
    s = (root / 'apps-script' / f'{name}.html').read_text(encoding='utf-8'); assert s.count('<head>') == 1, name; return s.replace('<head>', tag(c), 1)
for i in range(1, 9): (root / f'lesson{i}.html').write_text(page(f'lesson{i}', cfg), encoding='utf-8')
for name, to in (('index', ''), ('teacher', 'teacher.html')):
    (front / f'{name}.html').write_text(page(name, cfg2), encoding='utf-8')
    (root / f'{name}.html').write_text(f'''<!DOCTYPE html>
<html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>ห้องเรียนครูปาล์ม</title>
<script>location.replace('/krupalm/{to}' + location.search + location.hash);</script></head>
<body style="font-family:sans-serif;padding:30px;font-size:20px"><a href="/krupalm/{to}">ไปที่ห้องเรียนครูปาล์ม</a></body></html>
''', encoding='utf-8')
(front / 'api.js').write_text(api, encoding='utf-8'); (front / 'config.js').write_text(cfg2, encoding='utf-8'); (front / '.nojekyll').write_text('')
print('built lessons here, home and teacher pages in', front)
