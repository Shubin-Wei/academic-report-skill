"""README previews: four pages of each example, two rows per image.

    python make_preview.py      # writes ../../../assets/academic-report/preview.png (Chinese) and preview-en.png (English)
"""
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent.parent
ASSETS = HERE.parents[1] / "assets" / "academic-report"
# (pdf, page openers): the first page (skipping contents pages) whose text holds each opener; None = first page
ROWS = {
    "preview.png": [("docx/report.pdf", [None, "2资料与方法", "3结果", "参考文献"]),
                    ("latex/main.pdf", [None, "2资料与方法", "3结果", "参考文献"])],
    "preview-en.png": [("docx-en/report.pdf", [None, "2. Data and methods", "3. Results", "References"]),
                       ("docx-en/manuscript.pdf", [None, "Abstract", "3. Results", "Figure captions"])],
}
W, PAD = 480, 16


def pages(pdf, openers):
    doc = pymupdf.open(pdf)
    texts = ["".join(p.get_text().split()) for p in doc]  # whitespace differs between Word and LaTeX output
    out = []
    for key in openers:
        k = 0 if key is None else next(i for i, t in enumerate(texts)
                                         if "".join(key.split()) in t and "目录" not in t and "Contents" not in t)
        pix = doc[k].get_pixmap(matrix=pymupdf.Matrix(W / doc[k].rect.width, W / doc[k].rect.width))
        out.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    return out


def main():
    for name, rows in ROWS.items():
        grid = [pages(HERE / pdf, keys) for pdf, keys in rows]
        h = max(im.height for row in grid for im in row)
        img = Image.new("RGB", (PAD + 4 * (W + PAD), PAD + len(grid) * (h + PAD)), "#e6e6e6")
        draw = ImageDraw.Draw(img)
        for r, row in enumerate(grid):
            for c, im in enumerate(row):
                x, y = PAD + c * (W + PAD), PAD + r * (h + PAD)
                img.paste(im, (x, y))
                draw.rectangle([x - 1, y - 1, x + im.width, y + im.height], outline="#b0b0b0")
        img.save(ASSETS / name, optimize=True)
        print(ASSETS / name, img.size)


if __name__ == "__main__":
    main()
