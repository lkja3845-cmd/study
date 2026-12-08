"""index.html(공용 앱) → site/ 아이별 설치용 앱 생성. 사용: python3 tools/build.py"""
import json, pathlib, re
root = pathlib.Path(__file__).resolve().parent.parent
src = (root / 'index.html').read_text(encoding='utf-8')
site = root.parent if root.name == 'src' else root / 'site'  # 저장소: src/ → 루트에 출력
KIDS = {
  'c1': {'name': '수아 공부방', 'color': '#e63b2e', 'emoji': '🌷', 'theme': '#f3d6f0'},
  'y7': {'name': '지아 공부방', 'color': '#2f6fe0', 'emoji': '🎀', 'theme': '#ffd3e2'},
}
for who, k in KIDS.items():
    d = site / who; d.mkdir(parents=True, exist_ok=True)
    head = (f'<link rel="manifest" href="manifest.webmanifest">\n'
            f'<link rel="apple-touch-icon" href="icon-180.png">\n'
            f'<meta name="apple-mobile-web-app-capable" content="yes">\n'
            f'<meta name="mobile-web-app-capable" content="yes">\n'
            f'<meta name="apple-mobile-web-app-title" content="{k["name"]}">\n'
            f'<meta name="theme-color" content="{k["theme"]}">\n')
    cfg = json.loads((root / 'tools' / 'sheet.json').read_text(encoding='utf-8')) if (root / 'tools' / 'sheet.json').exists() else {}
    src2 = src.replace("const SHEET_URL='',SHEET_TOKEN='';", f"const SHEET_URL={json.dumps(cfg.get('url',''))},SHEET_TOKEN={json.dumps(cfg.get('token',''))};", 1)
    html = src2.replace('<html lang="ko">', f'<html lang="ko" data-who="{who}">', 1)
    html = re.sub(r'<title>.*?</title>', f'<title>{k["name"]}</title>\n' + head, html, count=1)
    html = html.replace('<h1>우리집 공부방</h1>', f'<h1>{k["emoji"]} {k["name"]}</h1>', 1)
    (d / 'index.html').write_text(html, encoding='utf-8')
    (d / 'manifest.webmanifest').write_text(json.dumps({
        'name': k['name'], 'short_name': k['name'], 'start_url': './', 'scope': './',
        'display': 'standalone', 'background_color': k['theme'], 'theme_color': k['theme'],
        'icons': [{'src': 'icon-192.png', 'sizes': '192x192', 'type': 'image/png'},
                  {'src': 'icon-512.png', 'sizes': '512x512', 'type': 'image/png', 'purpose': 'any maskable'}]},
        ensure_ascii=False, indent=1), encoding='utf-8')
(site / 'index.html').write_text('''<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>우리집 공부방</title>
<style>body{margin:0;min-height:100vh;display:grid;place-items:center;background:#ffd23f;font:20px/1.4 "Apple SD Gothic Neo","Malgun Gothic",sans-serif;color:#2b1a0e}main{display:grid;gap:16px;padding:24px;width:min(420px,100%)}a{display:block;padding:22px;border:3px solid #2b1a0e;border-radius:22px;background:#fffaf0;color:inherit;text-decoration:none;font-size:26px;box-shadow:0 6px 0 #2b1a0e}h1{margin:0 0 8px}</style></head>
<body><main><h1>우리집 공부방</h1><a href="c1/">수아 공부방 (8세)</a><a href="y7/">지아 공부방 (6세)</a><p>각 아이 태블릿에서 자기 공부방을 열고 "홈 화면에 추가"를 하세요.</p></main></body></html>''', encoding='utf-8')
print('built', [str(p.relative_to(site)) for p in sorted(site.rglob('*.html'))])
