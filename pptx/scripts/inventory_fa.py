"""Map slide objects and notes to stable locations in a source presentation."""

import argparse
import json

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def objects(shapes, parents=()):
    for shape in shapes:
        path = (*parents, shape.shape_id)
        item = {'path': path, 'name': shape.name, 'type': shape.shape_type.name}
        if shape.is_placeholder:
            item['placeholder'] = shape.placeholder_format.idx
        if shape.has_text_frame:
            item['text'] = shape.text
        if shape.has_table:
            item['rows'] = [[cell.text for cell in row.cells] for row in shape.table.rows]
        if shape.has_chart:
            item['chart'] = True
        yield item
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from objects(shape.shapes, path)


def inventory(path):
    deck = Presentation(path)
    for number, slide in enumerate(deck.slides, 1):
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        yield {'slide': number, 'id': slide.slide_id, 'layout': slide.slide_layout.name,
               'notes': notes.text if notes is not None else None,
               'objects': list(objects(slide.shapes))}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('presentation')
    args = parser.parse_args()
    print(json.dumps(list(inventory(args.presentation)), ensure_ascii=False, indent=2))
