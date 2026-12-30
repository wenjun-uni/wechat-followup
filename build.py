"""Bundle the offline application without third-party build tools."""
from pathlib import Path

root = Path(__file__).resolve().parent
html = (root / 'index.html').read_text(encoding='utf-8')
for name in ('xlsx.js', 'app.js'):
    tag = f'<script src="{name}"></script>'
    script = (root / name).read_text(encoding='utf-8')
    if html.count(tag) != 1 or '</script' in script.lower():
        raise ValueError(f'Check the script tag for {name}')
    html = html.replace(tag, f'<script>\n{script}\n</script>')
html = html.replace("script-src 'self' file:", "script-src 'unsafe-inline'")
out = root / 'dist' / 'index.html'
out.parent.mkdir(exist_ok=True)
out.write_text(html, encoding='utf-8')
print('Created dist/index.html')
