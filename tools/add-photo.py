#!/usr/bin/env python3
"""Закрепляет за новостью своё фото из Adobe Stock.
  python3 -I tools/add-photo.py <id новости> <номер фото> '<ссылка на скачивание>'
  python3 -I tools/add-photo.py --missing      новости, у которых ещё нет фото
Одно фото нельзя использовать дважды: скрипт откажет."""
import io, json, re, sys, urllib.request
from pathlib import Path
from PIL import Image, ImageOps

ROOT = Path(__file__).resolve().parent.parent
BOOK = ROOT / "data/photos.json"
book = json.loads(BOOK.read_text("utf8"))
items = {i["id"]: i for i in json.loads((ROOT / "data/items.json").read_text("utf8"))}

if sys.argv[1:] == ["--missing"]:
    for k, i in items.items():
        if k not in book["items"] and not str(i.get("image", "")).startswith("https://"):
            print(k, "|", i["title"])
    sys.exit()
if len(sys.argv) != 4:
    sys.exit(__doc__)
key, stock, url = sys.argv[1:]
if key not in items or not re.fullmatch(r"[\w.-]+", key):
    sys.exit(f"Нет такой новости в data/items.json: {key}")
if not stock.isdigit() or not url.startswith("https://"):
    sys.exit("Нужны номер фото и https-ссылка")
if key in book["items"]:
    sys.exit(f"У новости уже есть фото: {key}")
used = {p["stock"] for p in [*book["items"].values(), *book["spare"]]}
if int(stock) in used:
    sys.exit(f"Фото {stock} уже занято, выберите другое")
with urllib.request.urlopen(url, timeout=60) as r:
    pic = Image.open(io.BytesIO(r.read())).convert("RGB")
src = f"img/{key}.jpg"
ImageOps.fit(pic, (960, 540), Image.LANCZOS).save(ROOT / src, quality=74, optimize=True, progressive=True)
book["items"][key] = {"src": src, "stock": int(stock)}
BOOK.write_text(json.dumps(book, ensure_ascii=False, indent=1), "utf8")
print("Готово:", src)
