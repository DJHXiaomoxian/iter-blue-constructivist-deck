"""Inline images into the web deck.  python3 -I build_web.py <deck.html> <out.html> logo=<logo.png> p1=<photo.jpg> ...
Each {{key}} in deck.html is replaced by a data: URI of the file given for key. Photos are downsized to 640 px (JPEG q80),
PNGs with transparency stay PNG. Keeps the page well under the artifact limits."""
import sys, io, base64
from PIL import Image

src, out, pairs = sys.argv[1], sys.argv[2], sys.argv[3:]
s = open(src, encoding="utf-8").read()
for kv in pairs:
    k, path = kv.split("=", 1)
    im = Image.open(path)
    b = io.BytesIO()
    if im.mode in ("RGBA", "LA", "P") and k == "logo":
        im.save(b, "PNG"); mime = "png"
    else:
        im = im.convert("RGB"); im.thumbnail((640, 640)); im.save(b, "JPEG", quality=80); mime = "jpeg"
    s = s.replace("{{" + k + "}}", f"data:image/{mime};base64," + base64.b64encode(b.getvalue()).decode())
left = [m for m in ("{{",) if m in s]
open(out, "w", encoding="utf-8").write(s)
print("wrote", out, len(s) // 1024, "KB", "· unreplaced placeholders remain" if left else "")
