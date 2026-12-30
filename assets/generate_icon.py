"""Draw the app icon: a workbook page and a PDF page, on the app's blue squircle."""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw

SIZE = 512
OUT = Path(__file__).resolve().parent


def squircle(size: int, radius: int) -> Image.Image:
    layer = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)
    for y in range(size):
        ratio = y / size
        colour = (
            int(0 + ratio * 16),
            int(90 + ratio * 46),
            int(200 + ratio * 55),
            255,
        )
        draw.line([(0, y), (size, y)], fill=colour)
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle([18, 18, size - 18, size - 18], radius=radius, fill=255)
    out = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    out.paste(layer, (0, 0), mask=mask)
    return out


def draw_spreadsheet(base: Image.Image) -> None:
    draw = ImageDraw.Draw(base)
    left, top, right, bottom = 96, 132, 296, 380
    draw.rounded_rectangle([left, top, right, bottom], radius=16, fill=(255, 255, 255, 240))
    draw.rounded_rectangle([left, top, right, top + 42], radius=16, fill=(0, 120, 212, 255))
    draw.rectangle([left, top + 26, right, top + 42], fill=(0, 120, 212, 255))
    grid = (170, 190, 214, 255)
    for x in range(left + 50, right, 50):
        draw.line([(x, top + 42), (x, bottom)], fill=grid, width=3)
    for y in range(top + 88, bottom, 46):
        draw.line([(left, y), (right, y)], fill=grid, width=3)
    draw.line([(left, top + 42), (right, top + 42)], fill=grid, width=3)


def draw_pdf_page(base: Image.Image) -> None:
    draw = ImageDraw.Draw(base)
    left, top, right, bottom = 262, 176, 416, 392
    fold = 46
    draw.polygon(
        [(left, top), (right - fold, top), (right, top + fold), (right, bottom), (left, bottom)],
        fill=(255, 255, 255, 255),
    )
    draw.polygon(
        [(right - fold, top), (right - fold, top + fold), (right, top + fold)],
        fill=(206, 222, 240, 255),
    )
    for index, y in enumerate(range(top + 84, bottom - 24, 34)):
        width = 96 if index % 3 else 68
        draw.rounded_rectangle([left + 22, y, left + 22 + width, y + 10], radius=5,
                               fill=(190, 200, 214, 255))
    draw.rounded_rectangle([left + 22, top + 30, left + 96, top + 58], radius=8,
                           fill=(196, 43, 28, 255))
    draw.text((left + 34, top + 36), "PDF", fill=(255, 255, 255, 255))


def build() -> None:
    image = squircle(SIZE, 118)
    draw_spreadsheet(image)
    draw_pdf_page(image)
    image.save(OUT / "icon.png")
    sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    image.save(OUT / "icon.ico", sizes=sizes)
    print("wrote", OUT / "icon.png", "and", OUT / "icon.ico")


if __name__ == "__main__":
    build()
