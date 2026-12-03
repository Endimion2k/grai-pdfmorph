"""Iconița gr.AI PDF Morph: pagină cu bandă roșie și săgeată aurie, pe fundal negru."""
from pathlib import Path
from PIL import Image, ImageDraw

OUT = Path(__file__).resolve().parent / "assets" / "grai-pdfmorph.ico"


def draw(size):
    s = 8; c = size * s
    im = Image.new("RGBA", (c, c), (0, 0, 0, 0)); d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, c - 1, c - 1], int(c * .22), fill=(17, 17, 17))
    l, t, r, b = int(c * .20), int(c * .14), int(c * .62), int(c * .86)
    d.rounded_rectangle([l, t, r, b], int(c * .04), fill=(250, 250, 248))
    d.rectangle([l, int(c * .58), r, int(c * .72)], fill=(196, 30, 58))
    for i in range(3):
        y = t + int(c * (.10 + i * .11))
        d.rounded_rectangle([l + int(c * .06), y, r - int(c * .08), y + int(c * .035)], int(c * .017), fill=(220, 220, 215))
    gold = (212, 168, 75); w = int(c * .07)
    d.line([(int(c * .56), int(c * .40)), (int(c * .84), int(c * .40))], fill=gold, width=w)
    d.polygon([(int(c * .90), int(c * .40)), (int(c * .76), int(c * .29)), (int(c * .76), int(c * .51))], fill=gold)
    return im.resize((size, size), Image.LANCZOS)


sizes = [256, 128, 64, 48, 32, 16]
OUT.parent.mkdir(exist_ok=True)
draw(256).save(OUT, format="ICO", sizes=[(x, x) for x in sizes])
print(OUT, OUT.stat().st_size)
