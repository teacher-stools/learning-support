"""產生「離線單檔版」：把 index.html、js/、vendor/ 合成一個 html 檔，
存到 offline/學習扶助開班系統.html，可以在沒有網路的電腦上直接打開。

用法：python3 tools/build_offline.py
"""
import pathlib, re

root = pathlib.Path(__file__).resolve().parent.parent
html = (root / 'index.html').read_text(encoding='utf-8')

def inline(m):
    src = (root / m.group(1).split('?')[0]).read_text(encoding='utf-8')
    return '<script>\n' + src.replace('</script', '<\\/script') + '\n</script>'

html = re.sub(r'<script src="([^"]+)"></script>', inline, html)
out = root / 'offline' / '學習扶助開班系統.html'
out.parent.mkdir(exist_ok=True)
out.write_text(html, encoding='utf-8')
print(f'已產生 {out}（{out.stat().st_size // 1024} KB）')
