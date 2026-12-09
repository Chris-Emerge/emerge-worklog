"""Draw the Emerge Worklog icon: a navy-to-blue rounded tile with a white
clipboard, a few log lines and a green check, plus a small clock badge.

    python tools/make_icon.py                 # the built-in design
    python tools/make_icon.py "C:\\path\\logo.png"   # your own picture (png/jpg)
Writes worklog/assets/icon.ico (16-256 px) and icon.png (preview).
"""
from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent.parent
OUT = HERE / "worklog" / "assets"
S = 1024  # draw large, downsample for clean edges


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def draw(size=S):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    k = size / 1024

    # Background tile with a diagonal gradient.
    grad = Image.new("RGBA", (size, size))
    gd = ImageDraw.Draw(grad)
    top, bottom = (59, 130, 246), (15, 31, 61)
    for y in range(size):
        gd.line([(0, y), (size, y)], fill=lerp(top, bottom, y / size) + (255,))
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle([int(40 * k), int(40 * k), int(984 * k), int(984 * k)],
                                           radius=int(220 * k), fill=255)
    img.paste(grad, (0, 0), mask)
    d = ImageDraw.Draw(img)

    # Clipboard.
    white, ink = (255, 255, 255, 255), (15, 31, 61, 255)
    d.rounded_rectangle([280 * k, 220 * k, 744 * k, 830 * k], radius=70 * k, fill=white)
    d.rounded_rectangle([400 * k, 170 * k, 624 * k, 290 * k], radius=40 * k, fill=(203, 213, 225, 255))
    d.rounded_rectangle([440 * k, 200 * k, 584 * k, 250 * k], radius=25 * k, fill=ink)

    # Log lines with a check on the first.
    green = (16, 185, 129, 255)
    lw = int(44 * k)
    d.line([(345 * k, 420 * k), (390 * k, 465 * k), (465 * k, 375 * k)], fill=green, width=lw, joint="curve")
    for y, x2 in ((420, 680), (560, 680), (700, 600)):
        x1 = 510 if y == 420 else 345
        d.rounded_rectangle([x1 * k, (y - 22) * k, x2 * k, (y + 22) * k], radius=22 * k,
                            fill=(148, 163, 184, 255) if y != 420 else ink)

    # Clock badge, bottom right.
    cx, cy, r = 760 * k, 760 * k, 170 * k
    d.ellipse([cx - r - 22 * k, cy - r - 22 * k, cx + r + 22 * k, cy + r + 22 * k], fill=(15, 31, 61, 255))
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(37, 99, 235, 255))
    hw = int(36 * k)
    d.line([(cx, cy), (cx, cy - 105 * k)], fill=white, width=hw)
    d.line([(cx, cy), (cx + 80 * k, cy + 45 * k)], fill=white, width=hw)
    d.ellipse([cx - 26 * k, cy - 26 * k, cx + 26 * k, cy + 26 * k], fill=white)
    return img


def from_image(path: str) -> Image.Image:
    """Use your own picture: centered on a transparent square, scaled to 1024."""
    src = Image.open(path).convert("RGBA")
    side = max(src.size)
    sq = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    sq.paste(src, ((side - src.width) // 2, (side - src.height) // 2))
    return sq.resize((S, S), Image.LANCZOS)


def main():
    import sys
    OUT.mkdir(parents=True, exist_ok=True)
    big = from_image(sys.argv[1]) if len(sys.argv) > 1 else draw()
    big.resize((512, 512), Image.LANCZOS).save(OUT / "icon.png")
    big.resize((128, 128), Image.LANCZOS).save(HERE / "ui" / "icon.png")   # sidebar logo
    sizes = [(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48), (64, 64), (128, 128), (256, 256)]
    big.resize((256, 256), Image.LANCZOS).save(OUT / "icon.ico", sizes=sizes)
    print("wrote", OUT / "icon.ico")


if __name__ == "__main__":
    main()
