"""每次修改 js 後執行：在 index.html 的 js/*.js 後面加上 ?v=內容雜湊，
瀏覽器才會抓新版，不會一直用快取裡的舊程式。

用法：python3 tools/bump_version.py
"""
import hashlib, pathlib, re

root = pathlib.Path(__file__).resolve().parent.parent
idx = root / 'index.html'
html = idx.read_text(encoding='utf-8')

def tag(m):
    src = m.group(1)
    h = hashlib.sha1((root / src).read_bytes()).hexdigest()[:8]
    return f'<script src="{src}?v={h}"></script>'

html = re.sub(r'<script src="((?:js|vendor)/[^"?]+)(?:\?v=[^"]*)?"></script>', tag, html)
idx.write_text(html, encoding='utf-8')
print('已更新版本標記')
