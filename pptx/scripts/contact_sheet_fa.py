"""Create a right-to-left contact sheet from numbered Poppler slide PNGs."""

import argparse
from pathlib import Path
import re

from PIL import Image, ImageDraw


def contact_sheet(folder, output):
    slides = []
    for path in folder.glob('slide-*.png'):
        match = re.fullmatch(r'slide-(\d+)\.png', path.name)
        if match:
            slides.append((int(match[1]), path))
    if not slides:
        raise ValueError('No slide-N.png files found. Render the deck first.')
    slides.sort()
    if len(set(n for n, _ in slides)) != len(slides):
        raise ValueError('Duplicate page numbers. Use a fresh render folder.')
    columns = min(3, len(slides))
    canvas = Image.new('RGB', (columns * 384, ((len(slides) + columns - 1) // columns) * 240), '#e8edf0')
    draw = ImageDraw.Draw(canvas)
    for index, (number, path) in enumerate(slides):
        row, column = divmod(index, columns)
        left = (columns - column - 1) * 384
        top = row * 240
        with Image.open(path) as image:
            image.thumbnail((368, 207), Image.Resampling.LANCZOS)
            canvas.paste(image, (left + (384 - image.width) // 2, top + 8))
        draw.text((left + 179, top + 219), str(number), fill='#163247')
    with output.open('xb') as stream:
        canvas.save(stream, format='PNG')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    contact_sheet(args.folder, args.output)
