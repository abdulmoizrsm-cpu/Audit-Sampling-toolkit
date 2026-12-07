"""Copy web-src/xlsxw.js and web-src/wp.js into docs/index.html.

The web app is a single file so it works on GitHub Pages and offline. Edit the
scripts here, then run:  python web-src/build.py
"""

import re
from pathlib import Path

root = Path(__file__).resolve().parents[1]
page = root / "docs" / "index.html"
html = page.read_text(encoding="utf-8")
for name in ("xlsxw", "wp"):
    src = (root / "web-src" / f"{name}.js").read_text(encoding="utf-8")
    html, n = re.subn(rf'(<script id="{name}">\n).*?(</script>)', lambda m: m.group(1) + src + m.group(2),
                      html, count=1, flags=re.S)
    assert n == 1, f"script block {name} not found"
page.write_text(html, encoding="utf-8")
print("docs/index.html updated")
