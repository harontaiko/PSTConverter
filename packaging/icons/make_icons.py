#!/usr/bin/env python3
"""Draws the pixel-art app icon at 16 and 32 px and writes the PNG, .ico and .icns sizes (needs Pillow)."""
from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent

TILE = (31, 110, 99)
TILE_LIGHT = (52, 150, 135)
TILE_DARK = (18, 70, 63)
PAPER = (250, 250, 246)
PAPER_SHADE = (205, 212, 210)
INK = (36, 44, 48)
ARROW = (245, 166, 35)
ARROW_DARK = (176, 104, 10)
DRUM = (238, 204, 92)
DRUM_LIGHT = (252, 232, 160)
DRUM_DARK = (150, 112, 28)


def tile(d, n, r):
    d.rounded_rectangle([0, 0, n - 1, n - 1], radius=r, fill=TILE_DARK)
    d.rounded_rectangle([0, 0, n - 2, n - 2], radius=r, fill=TILE_LIGHT)
    d.rounded_rectangle([1, 1, n - 2, n - 2], radius=r - 1, fill=TILE)


def draw32():
    im = Image.new("RGBA", (32, 32), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    tile(d, 32, 5)

    d.rectangle([3, 4, 19, 15], fill=INK)
    d.rectangle([4, 5, 18, 14], fill=PAPER)
    d.line([4, 14, 18, 14], fill=PAPER_SHADE)
    d.line([4, 5, 11, 10], fill=INK)
    d.line([18, 5, 11, 10], fill=INK)
    d.line([4, 13, 8, 10], fill=PAPER_SHADE)
    d.line([18, 13, 14, 10], fill=PAPER_SHADE)

    d.rectangle([18, 17, 29, 28], fill=DRUM_DARK)
    d.rectangle([19, 18, 28, 27], fill=DRUM)
    d.line([19, 18, 28, 18], fill=DRUM_LIGHT)
    d.line([19, 19, 28, 19], fill=DRUM_LIGHT)
    d.line([19, 20, 28, 20], fill=DRUM_DARK)
    d.line([19, 23, 28, 23], fill=DRUM_DARK)
    d.line([19, 24, 28, 24], fill=DRUM_LIGHT)
    d.line([20, 21, 20, 22], fill=DRUM_LIGHT)
    d.line([20, 25, 20, 26], fill=DRUM_LIGHT)

    d.rectangle([7, 16, 9, 23], fill=ARROW)
    d.rectangle([7, 21, 13, 23], fill=ARROW)
    d.line([10, 24, 13, 24], fill=ARROW_DARK)
    d.line([7, 24, 9, 24], fill=ARROW_DARK)
    d.polygon([(14, 18), (17, 22), (14, 26)], fill=ARROW)
    d.line([(14, 26), (17, 23)], fill=ARROW_DARK)
    return im


def draw16():
    im = Image.new("RGBA", (16, 16), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    tile(d, 16, 3)

    d.rectangle([1, 2, 10, 8], fill=INK)
    d.rectangle([2, 3, 9, 7], fill=PAPER)
    d.point([(2, 3), (3, 4), (4, 5), (5, 6), (6, 6), (7, 5), (8, 4), (9, 3)], fill=INK)

    d.rectangle([10, 9, 14, 14], fill=DRUM_DARK)
    d.rectangle([11, 10, 13, 13], fill=DRUM)
    d.line([11, 10, 13, 10], fill=DRUM_LIGHT)
    d.line([11, 12, 13, 12], fill=DRUM_DARK)

    d.rectangle([3, 9, 4, 12], fill=ARROW)
    d.rectangle([3, 11, 7, 12], fill=ARROW)
    d.line([8, 10, 8, 13], fill=ARROW)
    d.line([9, 11, 9, 12], fill=ARROW)
    return im


def enlarge(im, factor):
    return im.resize((im.width * factor, im.height * factor), Image.NEAREST)


def main():
    small, base = draw16(), draw32()
    sizes = {
        16: small,
        32: base,
        48: enlarge(small, 3),
        64: enlarge(base, 2),
        128: enlarge(base, 4),
        256: enlarge(base, 8),
        512: enlarge(base, 16),
        1024: enlarge(base, 32),
    }
    for size in (16, 32, 48, 64, 128, 256):
        sizes[size].save(HERE / f"pstconverter-{size}.png", optimize=True)

    ico_sizes = (16, 32, 48, 64, 128, 256)
    sizes[256].save(
        HERE / "pstconverter.ico",
        sizes=[(s, s) for s in ico_sizes],
        append_images=[sizes[s] for s in ico_sizes],
    )
    sizes[1024].save(HERE / "pstconverter.icns", append_images=[sizes[s] for s in (16, 32, 64, 128, 256, 512)])


if __name__ == "__main__":
    main()
