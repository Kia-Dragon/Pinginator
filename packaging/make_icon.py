"""Draw packaging/pinginator.ico: a navy tile with a white node sending out green / yellow / red ping waves.

Run with the build environment's Python (needs Pillow):  build\\venv\\Scripts\\python packaging\\make_icon.py
"""

from pathlib import Path

from PIL import Image, ImageDraw

NAVY = (31, 78, 120, 255)          # report header blue
WHITE = (255, 255, 255, 255)
WAVES = [(112, 200, 120, 255),     # green   (Reachable)
         (255, 214, 0, 255),       # yellow  (Intermittent Ping)
         (240, 96, 96, 255)]       # red     (No Response)

SIZE = 1024                        # draw big, scale down for each icon size


def draw() -> Image.Image:
    img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    pad = SIZE * 0.04
    d.rounded_rectangle([pad, pad, SIZE - pad, SIZE - pad], radius=SIZE * 0.18, fill=NAVY)

    cx, cy = SIZE * 0.30, SIZE * 0.70          # node in the lower left, waves spread up and right
    node = SIZE * 0.085
    width = int(SIZE * 0.075)
    for i, color in enumerate(WAVES):
        r = SIZE * (0.24 + 0.17 * i)
        d.arc([cx - r, cy - r, cx + r, cy + r], start=-90, end=0, fill=color, width=width)
    d.ellipse([cx - node, cy - node, cx + node, cy + node], fill=WHITE)
    return img


def main() -> None:
    out = Path(__file__).with_name("pinginator.ico")
    draw().save(out, format="ICO", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    print(f"wrote {out}")


if __name__ == "__main__":
    main()
