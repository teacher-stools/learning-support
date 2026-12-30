"""把 templates/ 裡的 Word 範本轉成 js/templates.js（內建範本）。
換範本時：把新的 .docx 放進 templates/，修改下面的清單，執行 python3 tools/make_templates.py。
"""
import base64, json, pathlib

root = pathlib.Path(__file__).resolve().parent.parent
LIST = [  # 檔案、顯示名稱、適用年級（測驗時的年級）
    ('consent-grade2.docx', '116學年度學扶開班同意書2年級', '2'),
    ('consent-grade3-4.docx', '116學年度學扶開班同意書34年級', '34'),
    ('consent-grade5-6.docx', '116學年度學扶開班同意書56年級', '56'),
]
items = [{'id': 'builtin-' + f.split('.')[0], 'name': n, 'grades': g, 'builtin': True,
          'data': base64.b64encode((root / 'templates' / f).read_bytes()).decode()} for f, n, g in LIST]
out = root / 'js' / 'templates.js'
out.write_text('// 內建的報名表暨家長同意書範本（由 tools/make_templates.py 產生，請勿手動修改）\n'
               "'use strict';\nconst BUILTIN_TEMPLATES = " + json.dumps(items, ensure_ascii=False) + ';\n', encoding='utf-8')
print(f'已產生 {out}（{out.stat().st_size // 1024} KB）')
